// app/api/loxo/webhook/route.ts
// Loxo fires this endpoint whenever a placement is created.
// Register once: Loxo → Settings → Webhooks → Placement Created → this URL.
//
// Flow:
//   1. Verify webhook secret (optional but recommended)
//   2. Extract placement_id from payload
//   3. Fetch Loxo records → map to PlacementInvoice (job/company are optional)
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
    const placement = await getPlacement(placementId);

    // job_id is optional — guard before calling getJob to avoid a 404 crash
    const jobId = placement.job_id;
    const job = jobId
      ? await getJob(jobId).catch((err) => {
          console.warn(`[loxo/webhook] getJob(${jobId}) failed: ${err.message} — continuing`);
          return null;
        })
      : null;

    const companyId = job?.company_id;

    const [person, company] = await Promise.all([
      placement.person_id
        ? getPerson(placement.person_id).catch((err) => {
            console.warn(`[loxo/webhook] getPerson failed: ${err.message}`);
            return null;
          })
        : Promise.resolve(null),
      companyId
        ? getCompany(companyId).catch((err) => {
            console.warn(`[loxo/webhook] getCompany failed: ${err.message}`);
            return null;
          })
        : Promise.resolve(null),
    ]);

    const invoiceData = mapLoxoToInvoice(
      placement,
      job     ?? { id: 0, company_id: 0 },
      person  ?? { id: 0 },
      company ?? { id: 0 },
    );

    const draft = {
      id:              `loxo_${placementId}`,
      placementId,
      source:          'loxo_webhook',
      status:          'pending',
      createdAt:       new Date().toISOString(),
      candidateFullName:   invoiceData.candidateFullName   ?? '',
      institutionName:     invoiceData.institutionName     ?? '',
      recruiter:           invoiceData.recruiters?.[0]?.name ?? '',
      officialStartDate:   invoiceData.officialStartDate   ?? '',
      invoiceAmount:
        invoiceData.contractType === 'contingent'
          ? invoiceData.contingent?.invoiceAmount ?? 0
          : invoiceData.retained?.invoiceAmount   ?? 0,
      invoiceData,
    };

    const drafts = await readLoxoDrafts();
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