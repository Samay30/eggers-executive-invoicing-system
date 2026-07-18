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

// Small gap between per-placement Loxo call bursts so the scan stays
// under Loxo's rate limit instead of relying on 429 retries.
const PLACEMENT_PACING_MS = 250;

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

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

  // Subject shows both the candidate name and the placement number when we
  // have a name, e.g. "New Loxo placement — John Smith (Placement #46678)".
  // If the name didn't resolve, fall back to just the number.
  const subject = args.candidate
    ? `New Loxo placement — ${args.candidate} (Placement #${args.placementId})`
    : `New Loxo placement — Placement #${args.placementId}`;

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

  await sendMail({ to: NOTIFY_TO, subject, html });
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
  const errors: Array<{ placementId: number; error: string }> = [];
  let created = 0;

  for (const p of recent) {
    // One placement failing (rate limit, transient API error) must not
    // kill the whole scan — record it and move on. It'll be picked up
    // on the next run since no draft was created for it.
    try {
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

        // Loxo quirk: the placement DETAIL record can be missing person_id /
        // job_id even when the LIST item has the person/company nested right
        // on it — so if the mapper came up empty, fall back to the list item.
        const listPersonName  = p.person?.full_name || p.person?.name || '';
        const listCompanyName = p.job?.company?.name || p.company?.name || '';

        const draft: Draft = {
          id:                `loxo_${p.id}`,
          placementId:       p.id,
          source:            'loxo_scan',
          status:            'pending',
          createdAt:         new Date().toISOString(),
          candidateFullName: invoiceData.candidateFullName || listPersonName,
          institutionName:   invoiceData.institutionName   || listCompanyName,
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
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      console.error('[loxo/scan] placement', p.id, 'failed (continuing):', msg);
      errors.push({ placementId: p.id, error: msg });
    }

    // Pace the loop so back-to-back placements don't trip Loxo's rate limit.
    await sleep(PLACEMENT_PACING_MS);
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

  return { ok: true, scanned: recent.length, created, notified, errors };
}

// ── Forced resend (testing) ───────────────────────────────────────────
// GET /api/loxo/scan?resendPlacementId=46678 forces the notification
// email for that placement to send again, regardless of notifiedAt.
// Uses the existing draft's data if one exists, otherwise pulls the
// candidate/institution fresh from Loxo. Does NOT modify any drafts.
async function forceResend(placementId: number) {
  let candidate = '';
  let institution = '';

  const drafts = await readLoxoDrafts().catch(() => [] as Draft[]);
  const draft = (drafts as Draft[]).find((d) => d.placementId === placementId);

  if (draft) {
    candidate   = draft.candidateFullName || '';
    institution = draft.institutionName   || '';
  }

  // No draft, or the stored draft has a blank name (drafts created before
  // the name-resolution fix) — pull fresh from Loxo.
  if (!candidate || !institution) {
    const placement = await getPlacement(placementId); // throws if the ID is wrong
    const [person, job] = await Promise.all([
      placement.person_id ? getPerson(placement.person_id).catch(() => null) : Promise.resolve(null),
      placement.job_id    ? getJob(placement.job_id).catch(() => null)       : Promise.resolve(null),
    ]);
    const company = job?.company_id ? await getCompany(job.company_id).catch(() => null) : null;
    candidate   = candidate   || person?.full_name || [person?.first_name, person?.last_name].filter(Boolean).join(' ');
    institution = institution || company?.name || '';
  }

  await notifyNewPlacement({ placementId, candidate, institution });
  return { ok: true, resent: placementId, candidate, institution, sentTo: NOTIFY_TO, usedDraft: !!draft };
}

async function handle(req: NextRequest) {
  if (!isAuthorized(req)) {
    return NextResponse.json({ error: 'Not authorized' }, { status: 401 });
  }
  if (!process.env.LOXO_API_KEY) {
    return NextResponse.json({ error: 'LOXO_API_KEY not configured' }, { status: 500 });
  }
  try {
    const resendParam = req.nextUrl.searchParams.get('resendPlacementId');
    if (resendParam) {
      const placementId = Number(resendParam);
      if (!Number.isFinite(placementId) || placementId <= 0) {
        return NextResponse.json({ error: `Invalid resendPlacementId: ${resendParam}` }, { status: 400 });
      }
      return NextResponse.json(await forceResend(placementId));
    }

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