// app/api/loxo/webhook/route.ts
// Loxo fires this endpoint whenever a placement is created.
// Register this URL once via Loxo Settings → Webhooks (or run setup_webhook.py).
//
// Payload from Loxo:
//   { id: <placement_id>, job_id: <job_id>, person_id: <person_id>, ... }
//
// This route:
//   1. Extracts the placement_id from the payload
//   2. Fetches all 4 Loxo records (placement, job, person, company)
//   3. Maps them to a PlacementInvoice
//   4. Appends an entry to the invoice log in OneDrive so it appears
//      in the existing review dashboard as a "loxo_draft"

import { NextRequest, NextResponse } from 'next/server';
import { getPlacement, getJob, getPerson, getCompany } from '@/lib/loxo';
import { mapLoxoToInvoice } from '@/lib/loxoMapper';
import { readLogFile, writeLogFile } from '@/lib/graph';
import { emptyInvoice } from '@/lib/types';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

// Optional: verify Loxo webhook secret to reject forged requests.
// Set LOXO_WEBHOOK_SECRET in your env vars to match what you set in Loxo.
function verifyWebhookSecret(req: NextRequest): boolean {
  const secret = process.env.LOXO_WEBHOOK_SECRET;
  if (!secret) return true; // Secret not configured — allow all (not recommended for production)
  const incoming = req.headers.get('x-loxo-secret') ?? req.headers.get('x-webhook-secret');
  return incoming === secret;
}

export async function POST(request: NextRequest) {
  if (!verifyWebhookSecret(request)) {
    console.warn('[loxo/webhook] Rejected: invalid webhook secret');
    return NextResponse.json({ error: 'Forbidden' }, { status: 403 });
  }

  let payload: Record<string, unknown>;
  try {
    payload = await request.json();
  } catch {
    return NextResponse.json({ error: 'Invalid JSON payload' }, { status: 400 });
  }

  // Loxo can send the ID as `id`, `placement_id`, or nested under `data`
  const placementId =
    Number(payload.id ?? (payload as Record<string, Record<string, unknown>>).data?.id ?? 0);

  if (!placementId) {
    console.error('[loxo/webhook] No placement_id found in payload:', payload);
    return NextResponse.json({ error: 'No placement_id in payload' }, { status: 400 });
  }

  console.log('[loxo/webhook] Received placement_id:', placementId);

  try {
    const invoiceData = await collectInvoiceData(placementId);

    // Append to the OneDrive log so it shows up in the existing dashboard
    await appendToLog(placementId, invoiceData);

    console.log('[loxo/webhook] Invoice draft created for placement', placementId);
    return NextResponse.json({ ok: true, placementId });

  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    console.error('[loxo/webhook] Failed:', msg);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}

// ── Data collection ───────────────────────────────────────────────────

async function collectInvoiceData(placementId: number) {
  // Call 1: Placement → gives us job_id and person_id
  const placement = await getPlacement(placementId);
  console.log('[loxo/webhook] placement fetched, job_id:', placement.job_id);

  // Calls 2–4 in parallel once we have the IDs
  const [job, person, company] = await Promise.all([
    getJob(placement.job_id),
    getPerson(placement.person_id),
    // Company comes from the job, so we need the job first — but we
    // optimistically run getJob and then getCompany sequentially below
    Promise.resolve(null as null),
  ]);

  // Call 4: Company (needs job.company_id from Call 2)
  const companyData = await getCompany(job.company_id);

  return mapLoxoToInvoice(placement, job, person!, companyData);
}

// ── Log entry ─────────────────────────────────────────────────────────

async function appendToLog(placementId: number, invoiceData: Partial<ReturnType<typeof emptyInvoice>>) {
  const log = await readLogFile();

  const entry = {
    id:              `loxo_${placementId}`,
    source:          'loxo_webhook',
    placementId,
    status:          'draft',
    createdAt:       new Date().toISOString(),
    candidateName:   invoiceData.candidateFullName ?? '',
    institutionName: invoiceData.institutionName   ?? '',
    recruiter:       invoiceData.recruiters?.[0]?.name ?? '',
    startDate:       invoiceData.officialStartDate ?? '',
    invoiceAmount:
      invoiceData.contractType === 'contingent'
        ? invoiceData.contingent?.invoiceAmount ?? 0
        : invoiceData.retained?.invoiceAmount ?? 0,
    // Full invoice data stored so the review page can load it
    invoiceData,
  };

  (log as unknown[]).push(entry);
  await writeLogFile(log);
}
