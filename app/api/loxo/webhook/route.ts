// app/api/loxo/webhook/route.ts
// Loxo fires this endpoint whenever a placement is created.
// Register once: Loxo → Settings → Webhooks → Placement Created → this URL.
//
// Flow:
//   1. Verify webhook secret (optional but recommended)
//   2. Extract placement_id from payload
//   3. Fetch all 4 Loxo records → map to PlacementInvoice
//   4. Save to loxo_drafts.json in OneDrive so it appears in the sidebar

import { NextRequest, NextResponse } from 'next/server';
import { getPlacement, getJob, getPerson, getCompany } from '@/lib/loxo';
import { mapLoxoToInvoice } from '@/lib/loxoMapper';
import { readLoxoDrafts, writeLoxoDrafts } from '@/lib/graph';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

function verifySecret(req: NextRequest): boolean {
  const secret = process.env.LOXO_WEBHOOK_SECRET;
  if (!secret) return true;
  const incoming = req.headers.get('x-loxo-secret') ?? req.headers.get('x-webhook-secret');
  return incoming === secret;
}

export async function POST(request: NextRequest) {
  if (!verifySecret(request)) {
    return NextResponse.json({ error: 'Forbidden' }, { status: 403 });
  }

  let payload: Record<string, unknown>;
  try { payload = await request.json(); }
  catch { return NextResponse.json({ error: 'Invalid JSON' }, { status: 400 }); }

  const placementId = Number(
    payload.id ??
    (payload as Record<string, Record<string, unknown>>).data?.id ??
    0
  );
  if (!placementId) {
    return NextResponse.json({ error: 'No placement_id in payload' }, { status: 400 });
  }

  console.log('[loxo/webhook] placement_id:', placementId);

  try {
    // Call 1: Placement
    const placement = await getPlacement(placementId);
    // Call 2: Job
    const job = await getJob(placement.job_id);
    // Calls 3 & 4 in parallel
    const [person, company] = await Promise.all([
      getPerson(placement.person_id),
      getCompany(job.company_id),
    ]);

    const invoiceData = mapLoxoToInvoice(placement, job, person, company);

    // Build the draft entry — shape matches what the sidebar expects
    const draft = {
      id:              `loxo_${placementId}`,
      placementId,
      source:          'loxo_webhook',
      status:          'pending',                          // pending = not yet submitted
      createdAt:       new Date().toISOString(),
      candidateFullName:   invoiceData.candidateFullName   ?? '',
      institutionName:     invoiceData.institutionName     ?? '',
      recruiter:           invoiceData.recruiters?.[0]?.name ?? '',
      officialStartDate:   invoiceData.officialStartDate   ?? '',
      invoiceAmount:
        invoiceData.contractType === 'contingent'
          ? invoiceData.contingent?.invoiceAmount ?? 0
          : invoiceData.retained?.invoiceAmount   ?? 0,
      invoiceData, // full PlacementInvoice — loaded when recruiter clicks the draft
    };

    const drafts = await readLoxoDrafts();

    // Deduplicate by placementId — replace if webhook fires twice
    const deduped = (drafts as typeof draft[]).filter(
      (d) => d.placementId !== placementId
    );
    await writeLoxoDrafts([...deduped, draft]);

    console.log('[loxo/webhook] draft saved for placement', placementId);
    return NextResponse.json({ ok: true, placementId });

  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    console.error('[loxo/webhook] failed:', msg);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}