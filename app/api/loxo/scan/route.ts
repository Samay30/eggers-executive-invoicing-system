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
// Same message the webhook sends — Adrian gets a link straight to the
// Loxo Placements section (and the specific placement, once signed in).
// kind:
//   'new'       → first notification for a placement
//   'updated'   → placement changed in Loxo; the pending draft was refreshed
//   'restored'  → placement changed after its draft was deleted; draft restored
//   'post_submit' → placement changed AFTER the invoice was submitted/approved;
//                   nothing was modified — needs a human look
type NotifyKind = 'new' | 'updated' | 'restored' | 'post_submit';

async function notifyNewPlacement(args: {
  placementId: number;
  candidate:   string;
  institution: string;
  kind?:       NotifyKind;
}): Promise<void> {
  const kind = args.kind ?? 'new';
  const deepLink = APP_URL
    ? `${APP_URL.replace(/\/$/, '')}/invoices?placement=${args.placementId}#loxo-placements`
    : '';
  const candidate   = args.candidate   || `Placement #${args.placementId}`;
  const institution = args.institution || 'a client bank';

  // Subject shows both the candidate name and the placement number when we
  // have a name, e.g. "New Loxo placement — John Smith (Placement #46678)".
  // If the name didn't resolve, fall back to just the number.
  const who = args.candidate
    ? `${args.candidate} (Placement #${args.placementId})`
    : `Placement #${args.placementId}`;
  const subject =
    kind === 'updated'     ? `Updated Loxo placement — ${who}` :
    kind === 'restored'    ? `Loxo placement restored — ${who}` :
    kind === 'post_submit' ? `Loxo placement changed after submission — ${who}` :
                             `New Loxo placement — ${who}`;

  const lead =
    kind === 'updated'
      ? `<p>This placement was <strong>updated in Loxo</strong> after its draft was created. The draft in <strong>Loxo Placements</strong> has been refreshed with the new details.</p>`
    : kind === 'restored'
      ? `<p>This placement was <strong>updated in Loxo</strong> after its draft had been deleted from the portal. The draft has been <strong>restored</strong> with the new details and is pending again in <strong>Loxo Placements</strong>.</p>`
    : kind === 'post_submit'
      ? `<p>This placement was <strong>changed in Loxo after its invoice was already submitted or approved</strong>. Nothing was modified automatically — please compare the submitted invoice against the placement in Loxo.</p>`
      : `<p>A new placement has been made and is ready to approve in <strong>Loxo Placements</strong>.</p>`;

  const html =
    `<div style="font-family:Arial,sans-serif;font-size:14px;color:#1F1F1C;max-width:560px;">` +
    `<p>Hi Adrian,</p>` +
    lead +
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
  // Set by /api/loxo/drafts when a draft is deleted — used to decide
  // whether a later Loxo edit should restore it.
  deletedAt?: string;
  // Snapshot of the Loxo placement's updated_at the last time this draft
  // was created/refreshed. Change detection compares against this so one
  // Loxo edit produces exactly one notification, not one per scan.
  loxoUpdatedAt?: string;
  restoredAt?: string;
};

function ts(value: unknown): number {
  if (typeof value !== 'string' || !value) return NaN;
  return Date.parse(value);
}

// Loxo list/detail records aren't fully typed — pull updated_at defensively.
function loxoUpdatedAtOf(rec: unknown): string {
  const r = rec as Record<string, unknown> | null;
  const v = r?.updated_at ?? r?.updatedAt;
  return typeof v === 'string' ? v : '';
}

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
  const toNotify: Array<{ placementId: number; candidate: string; institution: string; ref: Draft; kind: NotifyKind }> = [];
  const errors: Array<{ placementId: number; error: string }> = [];
  let created = 0;
  let updated = 0;
  let restored = 0;

  // Fetch the placement detail + related records and map to invoice data.
  // Shared by the new-draft path and the refresh path.
  async function buildPlacementData(p: (typeof recent)[number]) {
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
    const candidateFullName = invoiceData.candidateFullName || p.person?.full_name || p.person?.name || '';
    const institutionName   = invoiceData.institutionName   || p.job?.company?.name || p.company?.name || '';

    return { placement, invoiceData, candidateFullName, institutionName };
  }

  function applyInvoiceData(draft: Draft, d: Awaited<ReturnType<typeof buildPlacementData>>) {
    draft.candidateFullName = d.candidateFullName;
    draft.institutionName   = d.institutionName;
    draft.recruiter         = d.invoiceData.recruiters?.[0]?.name ?? '';
    draft.officialStartDate = d.invoiceData.officialStartDate ?? '';
    draft.invoiceAmount     =
      d.invoiceData.contractType === 'contingent'
        ? d.invoiceData.contingent?.invoiceAmount ?? 0
        : d.invoiceData.retained?.invoiceAmount   ?? 0;
    draft.invoiceData = d.invoiceData as unknown as Record<string, unknown>;
  }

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
        const d = await buildPlacementData(p);

        const draft: Draft = {
          id:                `loxo_${p.id}`,
          placementId:       p.id,
          source:            'loxo_scan',
          status:            'pending',
          createdAt:         new Date().toISOString(),
          candidateFullName: '',
          institutionName:   '',
          recruiter:         '',
          officialStartDate: '',
          invoiceAmount:     0,
          invoiceData:       {},
          loxoUpdatedAt:     loxoUpdatedAtOf(d.placement) || loxoUpdatedAtOf(p) || new Date().toISOString(),
        };
        applyInvoiceData(draft, d);
        next.push(draft);
        byId.set(p.id, draft);
        created++;
        toNotify.push({ placementId: p.id, candidate: draft.candidateFullName, institution: draft.institutionName, ref: draft, kind: 'new' });
        continue;
      }

      // ── Existing draft: change detection ─────────────────────────────
      // Compare Loxo's updated_at against the draft's snapshot. Loxo reuses
      // the SAME placement record when a candidate is pulled out of Hired
      // and re-placed with new parameters — no new ID, no webhook — so this
      // is the only way those changes surface.
      const listUpdated = loxoUpdatedAtOf(p);
      let placementUpdated = listUpdated;
      let detail: Awaited<ReturnType<typeof buildPlacementData>> | null = null;

      if (!placementUpdated) {
        // List response doesn't carry updated_at — pull the detail record.
        detail = await buildPlacementData(p);
        placementUpdated = loxoUpdatedAtOf(detail.placement);
      }

      const updatedMs = ts(placementUpdated);

      if (existing.deleted) {
        // Deleted drafts only come back if the placement changed AFTER the
        // deletion. Drafts deleted before deletedAt existed stay deleted —
        // predictable beats clever here.
        const deletedMs = ts(existing.deletedAt);
        if (Number.isFinite(updatedMs) && Number.isFinite(deletedMs) && updatedMs > deletedMs) {
          detail = detail ?? await buildPlacementData(p);
          applyInvoiceData(existing, detail);
          existing.deleted = false;
          existing.restoredAt = new Date().toISOString();
          existing.status = 'pending';
          existing.loxoUpdatedAt = placementUpdated;
          restored++;
          toNotify.push({ placementId: p.id, candidate: existing.candidateFullName, institution: existing.institutionName, ref: existing, kind: 'restored' });
        }
      } else {
        const baselineMs = ts(existing.loxoUpdatedAt) || ts(existing.createdAt);
        const changed = Number.isFinite(updatedMs) && Number.isFinite(baselineMs) && updatedMs > baselineMs;

        if (changed && existing.status === 'pending') {
          // Refresh the pending draft with the new parameters and notify.
          detail = detail ?? await buildPlacementData(p);
          applyInvoiceData(existing, detail);
          existing.loxoUpdatedAt = placementUpdated;
          updated++;
          toNotify.push({ placementId: p.id, candidate: existing.candidateFullName, institution: existing.institutionName, ref: existing, kind: 'updated' });
        } else if (changed) {
          // Submitted/approved: never silently rewrite financial data that
          // someone already acted on — alert a human instead. Snapshot the
          // timestamp so this alerts once per Loxo edit, not every 10 min.
          existing.loxoUpdatedAt = placementUpdated;
          updated++;
          toNotify.push({ placementId: p.id, candidate: existing.candidateFullName, institution: existing.institutionName, ref: existing, kind: 'post_submit' });
        } else if (
          existing.source === 'loxo_scan' &&
          !existing.notifiedAt &&
          existing.status === 'pending'
        ) {
          // We created this draft earlier but the notification hadn't gone out
          // (e.g. a transient email failure). Retry it — never re-notify
          // webhook drafts or anything already notified.
          toNotify.push({ placementId: p.id, candidate: existing.candidateFullName, institution: existing.institutionName, ref: existing, kind: 'new' });
        }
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
      // notifiedAt marks the FIRST (new) notification only — update/restore
      // dedup is handled by the loxoUpdatedAt snapshot.
      if (n.kind === 'new') n.ref.notifiedAt = new Date().toISOString();
      notified++;
    } catch (err) {
      console.error('[loxo/scan] notify failed for placement', n.placementId, err instanceof Error ? err.message : err);
    }
  }

  if (created > 0 || notified > 0 || updated > 0 || restored > 0) {
    await writeLoxoDrafts(next);
  }

  return { ok: true, scanned: recent.length, created, updated, restored, notified, errors };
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