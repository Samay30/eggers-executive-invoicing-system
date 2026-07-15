// app/api/loxo/scan/route.ts
// Reliable, webhook-independent detection of new Loxo placements.
//
// The webhook (/api/loxo/webhook) only fires if Loxo is configured to call
// it. This scan does the same job on a schedule: it lists recent placements,
// and for any that are currently HIRED and don't yet have a draft, it creates
// a pending draft (so the placement stays in Loxo Placements until approved)
// and emails Adrian once that "a new placement is ready to approve".
//
// Triggers:
//   • Vercel Cron (see vercel.json) — works even when no browser is open.
//   • The portal calls it on load and every few minutes while open.
//
// De-dup: a placement is only notified when its draft is first created here
// (source 'loxo_scan'). Webhook-created drafts already notified, so they are
// never re-notified. notifiedAt lets a failed notification retry next run.

import { NextRequest, NextResponse } from 'next/server';
import { getSession } from '@/lib/auth';
import {
  listPlacements,
  checkPlacementHired,
  getPlacement,
  getJob,
  getPerson,
  getCompany,
} from '@/lib/loxo';
import { mapLoxoToInvoice } from '@/lib/loxoMapper';
import { readLoxoDrafts, writeLoxoDrafts } from '@/lib/graph';
import { sendMail } from '@/lib/mailer';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

const NOTIFY_TO  = (process.env.PLACEMENT_NOTIFY_TO || 'adrianr@eggersesearch.com').trim();
const APP_URL    = (process.env.NEXT_PUBLIC_APP_URL || process.env.APP_URL || '').trim();
const LOOKBACK_DAYS = Math.max(1, Math.min(30, Number(process.env.SCAN_LOOKBACK_DAYS || '3')));

function esc(s: string): string {
  return String(s || '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

// Same message the webhook sends — Adrian gets a link straight to the
// Loxo Placements section (and the specific placement, once signed in).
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
    `<p>A new placement has been made and is ready to approve in <strong>Loxo Placements</strong>.</p>` +
    `<table cellpadding="3">` +
    `<tr><td style="color:#666;padding-right:14px;">Candidate:</td><td><strong>${esc(candidate)}</strong></td></tr>` +
    `<tr><td style="color:#666;">Institution:</td><td>${esc(institution)}</td></tr>` +
    `</table>` +
    (deepLink
      ? `<p><a href="${esc(deepLink)}" style="display:inline-block;padding:9px 18px;background:#1F4F8A;color:#fff;text-decoration:none;border-radius:6px;font-weight:600;font-size:13px;">View in Loxo Placements →</a></p>`
      : `<p>Open the Invoice Portal and check the Loxo Placements section to review it.</p>`) +
    `</div>`;

  await sendMail({ to: NOTIFY_TO, subject: `New Loxo placement — ${candidate}`, html });
}

// Authorize: a signed-in user, a Vercel Cron invocation, or a matching
// CRON_SECRET bearer token.
function isAuthorized(req: NextRequest): boolean {
  if (getSession()) return true;
  if (req.headers.get('x-vercel-cron')) return true;
  const cronSecret = process.env.CRON_SECRET;
  if (cronSecret && req.headers.get('authorization') === `Bearer ${cronSecret}`) return true;
  return false;
}

type Draft = {
  id: string;
  placementId: number;
  source?: string;
  status: 'pending' | 'submitted' | 'approved';
  createdAt: string;
  candidateFullName: string;
  institutionName: string;
  recruiter: string;
  officialStartDate: string;
  invoiceAmount: number;
  invoiceData: Record<string, unknown>;
  deleted?: boolean;
  notifiedAt?: string;
};

async function runScan() {
  const sinceMs = Date.now() - LOOKBACK_DAYS * 24 * 60 * 60 * 1000;

  const { placements } = await listPlacements();
  const recent = placements.filter(
    (p) => !p.created_at || new Date(p.created_at).getTime() >= sinceMs
  );

  const drafts = (await readLoxoDrafts()) as Draft[];
  const byId = new Map<number, Draft>();
  for (const d of drafts) {
    if (d && typeof d.placementId === 'number') byId.set(d.placementId, d);
  }

  const next: Draft[] = [...drafts];
  const toNotify: Array<{ placementId: number; candidate: string; institution: string; ref: Draft }> = [];
  let created = 0;

  for (const p of recent) {
    // Only act on placements Loxo currently reports as hired.
    const check = await checkPlacementHired({
      id:        p.id,
      job_id:    p.job_id    ?? p.job?.id,
      person_id: p.person_id ?? p.person?.id,
    });
    if (check.verdict === 'not_hired') continue;

    const existing = byId.get(p.id);

    if (!existing) {
      // Brand-new placement — build a full draft (mirrors the webhook).
      const placement = await getPlacement(p.id);
      const jobId = placement.job_id;
      const job = jobId ? await getJob(jobId).catch(() => null) : null;
      const companyId = job?.company_id;
      const [person, company] = await Promise.all([
        placement.person_id ? getPerson(placement.person_id).catch(() => null) : Promise.resolve(null),
        companyId ? getCompany(companyId).catch(() => null) : Promise.resolve(null),
      ]);

      const invoiceData = mapLoxoToInvoice(
        placement,
        job     ?? { id: 0, company_id: 0 },
        person  ?? { id: 0 },
        company ?? { id: 0 },
      );

      // Fallbacks straight from the placement list item (`p`), which Loxo
      // already returns for free from listPlacements() — no extra API calls.
      // Covers both: getPerson/getCompany failing outright, AND
      // mapLoxoToInvoice producing an empty string (its `??` chain won't
      // catch that, since '' is not null/undefined).
      const candidateFallback   = p.person?.full_name || p.person?.name || '';
      const institutionFallback = p.company?.name || p.job?.company?.name || '';

      const draft: Draft = {
        id:                `loxo_${p.id}`,
        placementId:       p.id,
        source:            'loxo_scan',
        status:            'pending',
        createdAt:         new Date().toISOString(),
        candidateFullName: invoiceData.candidateFullName || candidateFallback,
        institutionName:   invoiceData.institutionName   || institutionFallback,
        recruiter:         invoiceData.recruiters?.[0]?.name ?? '',
        officialStartDate: invoiceData.officialStartDate ?? '',
        invoiceAmount:
          invoiceData.contractType === 'contingent'
            ? invoiceData.contingent?.invoiceAmount ?? 0
            : invoiceData.retained?.invoiceAmount   ?? 0,
        invoiceData: invoiceData as unknown as Record<string, unknown>,
      };
      next.push(draft);
      byId.set(p.id, draft);
      created++;
      toNotify.push({ placementId: p.id, candidate: draft.candidateFullName, institution: draft.institutionName, ref: draft });
    } else if (
      existing.source === 'loxo_scan' &&
      !existing.notifiedAt &&
      !existing.deleted &&
      existing.status === 'pending'
    ) {
      // We created this draft earlier but the notification hadn't gone out
      // (e.g. a transient email failure). Retry it — never re-notify
      // webhook drafts or anything already notified.
      toNotify.push({ placementId: p.id, candidate: existing.candidateFullName, institution: existing.institutionName, ref: existing });
    }
  }

  let notified = 0;
  for (const n of toNotify) {
    try {
      await notifyNewPlacement(n);
      n.ref.notifiedAt = new Date().toISOString();
      notified++;
    } catch (err) {
      console.error('[loxo/scan] notify failed for placement', n.placementId, err instanceof Error ? err.message : err);
    }
  }

  if (created > 0 || notified > 0) {
    await writeLoxoDrafts(next);
  }

  return { ok: true, scanned: recent.length, created, notified };
}

async function handle(req: NextRequest) {
  if (!isAuthorized(req)) {
    return NextResponse.json({ error: 'Not authorized' }, { status: 401 });
  }
  if (!process.env.LOXO_API_KEY) {
    return NextResponse.json({ error: 'LOXO_API_KEY not configured' }, { status: 500 });
  }
  try {
    const result = await runScan();
    return NextResponse.json(result);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    console.error('[loxo/scan] failed:', msg);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}

// GET = Vercel Cron; POST = portal trigger. Both run the same scan.
export async function GET(req: NextRequest)  { return handle(req); }
export async function POST(req: NextRequest) { return handle(req); }