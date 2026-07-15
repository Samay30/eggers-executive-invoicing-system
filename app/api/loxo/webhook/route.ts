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
import { getPlacement, getJob, getPersonWithRetry, getCompany } from '@/lib/loxo';
import { mapLoxoToInvoice } from '@/lib/loxoMapper';
import { readLoxoDrafts, writeLoxoDrafts } from '@/lib/graph';
import { sendMail } from '@/lib/mailer';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';
// This route chains several external calls (Loxo placement/job/person/company
// fetches, a Graph read+write for the draft file, then an email send). With
// no override, Vercel's default function timeout can be tight enough that a
// slow step silently kills the request before the notification email ever
// sends. Widening it here costs nothing on a run that finishes quickly.
export const maxDuration = 30;

// Who gets the "new placement" notification, and the base URL used to build
// the deep link back into the portal's Loxo Placements section.
const NOTIFY_TO = (process.env.PLACEMENT_NOTIFY_TO || 'adrianr@eggersesearch.com').trim();
const APP_URL   = (process.env.NEXT_PUBLIC_APP_URL || process.env.APP_URL || '').trim();

function esc(s: string): string {
  return String(s || '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

// Email Adrian when a new placement lands, with a link straight to the
// Loxo Placements section (and the specific placement, when authenticated).
async function notifyNewPlacement(args: {
  placementId: number;
  candidate:   string;
  institution: string;
}): Promise<void> {
  const deepLink = APP_URL
    ? `${APP_URL.replace(/\/$/, '')}/invoices?placement=${args.placementId}#loxo-placements`
    : '';
  const candidate   = args.candidate   || `Placement #${args.placementId}`;
  const institution = args.institution || 'a client bank';

  const html =
    `<div style="font-family:Arial,sans-serif;font-size:14px;color:#1F1F1C;max-width:560px;">` +
    `<p>Hi Adrian,</p>` +
    `<p>A new placement has been made and is ready in <strong>Loxo Placements</strong>.</p>` +
    `<table cellpadding="3">` +
    `<tr><td style="color:#666;padding-right:14px;">Candidate:</td><td><strong>${esc(candidate)}</strong></td></tr>` +
    `<tr><td style="color:#666;">Institution:</td><td>${esc(institution)}</td></tr>` +
    `</table>` +
    (deepLink
      ? `<p><a href="${esc(deepLink)}" style="display:inline-block;padding:9px 18px;background:#1F4F8A;color:#fff;text-decoration:none;border-radius:6px;font-weight:600;font-size:13px;">View in Loxo Placements →</a></p>`
      : `<p>Open the Invoice Portal and check the Loxo Placements section to review it.</p>`) +
    `</div>`;

  await sendMail({
    to:      NOTIFY_TO,
    subject: `New Loxo placement — ${candidate}`,
    html,
  });
}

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

  // Fetch full placement/job/person/company detail. If ANY of this fails
  // (e.g. Loxo rate-limiting — a 429 storm on unrelated endpoints can still
  // cause getPlacement itself to fail), we still want Adrian notified that
  // *something* landed, rather than the whole request dying here with no
  // draft and no email. Degrade to a bare "Placement #<id>" notification —
  // the placement can be refreshed from Loxo later once things clear up.
  let invoiceData: Partial<import('@/lib/types').PlacementInvoice> | null = null;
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
    const personId  = placement.person_id ?? placement.person?.id;

    const [person, company] = await Promise.all([
      personId
        ? getPersonWithRetry(personId)
        : Promise.resolve(null),
      companyId
        ? getCompany(companyId).catch((err) => {
            console.warn(`[loxo/webhook] getCompany failed: ${err.message}`);
            return null;
          })
        : Promise.resolve(null),
    ]);

    invoiceData = mapLoxoToInvoice(
      placement,
      job     ?? { id: 0, company_id: 0 },
      person  ?? { id: 0 },
      company ?? { id: 0 },
    );
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    console.error(
      `[loxo/webhook] could not load full detail for placement ${placementId} ` +
      `— sending a bare notification instead of failing silently:`, msg,
    );
  }

  const draft = {
    id:              `loxo_${placementId}`,
    placementId,
    source:          'loxo_webhook',
    status:          'pending',
    createdAt:       new Date().toISOString(),
    candidateFullName:   invoiceData?.candidateFullName   ?? '',
    institutionName:     invoiceData?.institutionName     ?? '',
    recruiter:           invoiceData?.recruiters?.[0]?.name ?? '',
    officialStartDate:   invoiceData?.officialStartDate   ?? '',
    invoiceAmount:
      invoiceData?.contractType === 'contingent'
        ? invoiceData?.contingent?.invoiceAmount ?? 0
        : invoiceData?.retained?.invoiceAmount    ?? 0,
    invoiceData: invoiceData ?? {},
  };

  // Saving the draft is best-effort too — a Graph/OneDrive hiccup shouldn't
  // stop Adrian from being notified either.
  try {
    const drafts = await readLoxoDrafts();
    const deduped = (drafts as typeof draft[]).filter(
      (d) => d.placementId !== placementId
    );
    await writeLoxoDrafts([...deduped, draft]);
    console.log('[loxo/webhook] draft saved for placement', placementId);
  } catch (draftErr) {
    const m = draftErr instanceof Error ? draftErr.message : String(draftErr);
    console.error('[loxo/webhook] draft save failed (continuing to notify anyway):', m);
  }

  // Notify Adrian that a new placement is ready to review. Email failures
  // must NOT fail the webhook — Loxo would otherwise retry endlessly.
  try {
    await notifyNewPlacement({
      placementId,
      candidate:   draft.candidateFullName,
      institution: draft.institutionName,
    });
    console.log('[loxo/webhook] notification sent for placement', placementId);
  } catch (notifyErr) {
    const m = notifyErr instanceof Error ? notifyErr.message : String(notifyErr);
    console.error('[loxo/webhook] notification failed (continuing):', m);
  }

  return NextResponse.json({ ok: true, placementId, degraded: !invoiceData });
}