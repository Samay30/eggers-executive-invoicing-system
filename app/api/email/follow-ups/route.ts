// app/api/email/follow-ups/route.ts
// Post-placement follow-up reminders, fired from Approve & Send AFTER the
// start-date invoice/invite has already gone out. Each is a standalone
// calendar invite (PUBLISH ICS) dated relative to the candidate's official
// start date:
//
//   1. CHECK-IN  (start + 90d) → recruiter(s) who made the placement.
//      Reminder to call the placed candidate and the hiring manager.
//   2. GIFT      (start + 10d) → Adrian (FOLLOWUP_GIFT_TO).
//      Reminder to send a thank-you or gift to the client stakeholders.
//   3. PLACEMENT (start + 100d, i.e. ~90d after the thank-you) → Adrian.
//      "{Candidate} Placement Follow-Up" — check in on the placement /
//      client relationship.
//
// Offsets are overridable per request (checkinOffsetDays / giftOffsetDays /
// placementFollowUpOffsetDays); the placement default tracks gift + 90 so it
// stays "90 days after the thank-you" if the gift offset is ever changed.
//
// Purely additive — never touches the invoice email or the start-date invite.
// The client treats the result as non-fatal so a follow-up hiccup can't block
// an invoice that already sent. Reuses the same SMTP/Graph sendMail path and
// test-mode redirect (EMAIL_TEST_RECIPIENT) as the start-date invite.

import { NextRequest, NextResponse } from 'next/server';
import { getSession } from '@/lib/auth';
import {
  sendMail,
  buildFollowUpInviteICS,
  getFollowUpGiftRecipient,
  addDaysISO,
} from '@/lib/mailer';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

interface Contact { name?: string; position?: string; email?: string; phone?: string }
interface RecruiterRef { name?: string; email?: string }

interface Body {
  invoiceId:                    string;
  candidateFullName?:           string;
  newPosition?:                 string;
  institutionName?:             string;
  bankLocationMarket?:          string;
  officialStartDate?:           string;   // ISO YYYY-MM-DD
  recruiters?:                  RecruiterRef[];
  hiringOfficials?:             Contact[];
  apContact?:                   Contact;
  checkinOffsetDays?:           number;    // recruiter check-in (default 90)
  giftOffsetDays?:              number;    // Adrian thank-you / gift (default 10)
  placementFollowUpOffsetDays?: number;    // Adrian placement follow-up (default gift + 90)
  replyTo?:                     string;
}

function escapeHtml(s: string): string {
  return String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

// "Name, Title (555-1234 · name@bank.com)" — drops empty pieces gracefully.
function contactLine(c: Contact): string {
  const who   = [c.name, c.position].map((x) => (x || '').trim()).filter(Boolean).join(', ');
  const reach = [c.phone, c.email].map((x) => (x || '').trim()).filter(Boolean).join(' \u00b7 ');
  if (who && reach) return `${who} (${reach})`;
  return who || reach || '';
}

function hasAny(c?: Contact): boolean {
  return !!c && !!(c.name || c.email || c.phone);
}

function posInt(n: unknown, fallback: number): number {
  return Number.isFinite(n) && (n as number) > 0 ? Math.round(n as number) : fallback;
}

export async function POST(request: NextRequest) {
  const session = getSession();
  if (!session) {
    return NextResponse.json({ error: 'Not authenticated.' }, { status: 401 });
  }
  if (session.role !== 'approver') {
    return NextResponse.json({ error: 'Only the approver can schedule follow-ups.' }, { status: 403 });
  }

  let body: Body;
  try {
    body = await request.json();
  } catch {
    return NextResponse.json({ error: 'Invalid request body.' }, { status: 400 });
  }
  if (!body.invoiceId) {
    return NextResponse.json({ error: 'Missing invoiceId.' }, { status: 400 });
  }

  const start = (body.officialStartDate || '').trim();

  const checkinOffset   = posInt(body.checkinOffsetDays, 90);            // recruiter check-in
  const giftOffset      = posInt(body.giftOffsetDays, 10);               // Adrian thank-you / gift
  const placementOffset = posInt(body.placementFollowUpOffsetDays, giftOffset + 90); // ~90d after gift

  const checkinDate   = addDaysISO(start, checkinOffset);
  const giftDate      = addDaysISO(start, giftOffset);
  const placementDate = addDaysISO(start, placementOffset);

  if (!checkinDate || !giftDate || !placementDate) {
    // No usable start date → nothing to schedule. 422 so the client can warn
    // without treating it as a hard server error.
    return NextResponse.json(
      { ok: false, error: 'No valid official start date — follow-ups skipped.' },
      { status: 422 },
    );
  }

  const candidate = (body.candidateFullName || 'the candidate').trim();
  const bank      = (body.institutionName   || 'the client').trim();
  const market    = (body.bankLocationMarket || '').trim();
  const position  = (body.newPosition || '').trim();

  const hiring = (body.hiringOfficials || []).filter(hasAny);
  const ap     = hasAny(body.apContact) ? (body.apContact as Contact) : null;
  const stakeholders: Contact[] = [...hiring, ...(ap ? [ap] : [])];
  const giftRecipient = getFollowUpGiftRecipient();

  const results: Record<string, unknown> = {};
  const errors: string[] = [];

  // ── 1. Recruiter check-in (start + 90d) ───────────────────────────
  const recruiters = (body.recruiters || [])
    .map((r) => ({ name: (r.name || '').trim(), email: (r.email || '').trim() }))
    .filter((r) => r.email)
    .filter((r, i, arr) => arr.findIndex((x) => x.email.toLowerCase() === r.email.toLowerCase()) === i);

  if (recruiters.length > 0) {
    const attendee = recruiters[0].email;
    const cc       = recruiters.slice(1).map((r) => r.email);
    const summary  = `${checkinOffset}-Day Check-In: ${candidate} @ ${bank}`;
    const intro    = `${checkinOffset}-day check-in for your placement of ${candidate}${position ? ` (${position})` : ''} at ${bank}${market ? `, ${market}` : ''}.`;

    const description = [
      intro,
      '',
      'Call the placed candidate and the hiring manager to make sure things are going well.',
      '',
      'Hiring manager / client contacts:',
      hiring.length > 0 ? hiring.map(contactLine).filter(Boolean).join('\n') : 'On file with the placement.',
    ].join('\n');

    const htmlDescription = [
      '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1F1F1C;line-height:1.55;max-width:560px;">',
      `<p>${checkinOffset}-day check-in for your placement of <strong>${escapeHtml(candidate)}</strong>${position ? ` (${escapeHtml(position)})` : ''} at <strong>${escapeHtml(bank)}</strong>${market ? `, ${escapeHtml(market)}` : ''}.</p>`,
      '<p>Call the placed candidate and the hiring manager to make sure things are going well.</p>',
      hiring.length > 0
        ? `<p><strong>Hiring manager / client contacts:</strong><br>${hiring.map((c) => escapeHtml(contactLine(c))).filter(Boolean).join('<br>')}</p>`
        : '<p><strong>Hiring manager:</strong> on file with the placement.</p>',
      '</div>',
    ].join('\n');

    try {
      const { ics } = buildFollowUpInviteICS({
        uid: `ees-followup-checkin-${body.invoiceId}@eggersesearch.com`,
        date: checkinDate,
        summary,
        description,
        htmlDescription,
      });
      const r = await sendMail({
        to: attendee, cc, subject: summary,
        html: htmlDescription, text: description,
        replyTo: body.replyTo, icsContent: ics,
      });
      results.checkin = { ok: true, sentTo: r.redirectedTo || attendee, date: checkinDate, testRedirect: r.redirectedTo || null };
    } catch (err: any) {
      const msg = err?.message || 'check-in invite failed';
      console.error('[follow-ups] check-in failed:', msg);
      results.checkin = { ok: false, error: msg };
      errors.push(`check-in: ${msg}`);
    }
  } else {
    results.checkin = { ok: false, skipped: true, reason: 'no recruiter email on the placement' };
  }

  // ── 2. Adrian client thank-you / gift (start + 10d) ───────────────
  {
    const summary = `Client Thank-You / Gift: ${bank}`;
    const intro   = `Send a thank-you note or gift to the client stakeholders at ${bank}${market ? `, ${market}` : ''} following the placement of ${candidate}${position ? ` (${position})` : ''}.`;

    const description = [
      intro,
      '',
      'A marketing / relationship touch to keep the client warm.',
      '',
      'Client stakeholders:',
      stakeholders.length > 0 ? stakeholders.map(contactLine).filter(Boolean).join('\n') : 'On file with the placement.',
    ].join('\n');

    const htmlDescription = [
      '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1F1F1C;line-height:1.55;max-width:560px;">',
      `<p>Send a thank-you note or gift to the client stakeholders at <strong>${escapeHtml(bank)}</strong>${market ? `, ${escapeHtml(market)}` : ''} following the placement of <strong>${escapeHtml(candidate)}</strong>${position ? ` (${escapeHtml(position)})` : ''}.</p>`,
      '<p>A marketing / relationship touch to keep the client warm.</p>',
      stakeholders.length > 0
        ? `<p><strong>Client stakeholders:</strong><br>${stakeholders.map((c) => escapeHtml(contactLine(c))).filter(Boolean).join('<br>')}</p>`
        : '<p><strong>Client stakeholders:</strong> on file with the placement.</p>',
      '</div>',
    ].join('\n');

    try {
      const { ics } = buildFollowUpInviteICS({
        uid: `ees-followup-gift-${body.invoiceId}@eggersesearch.com`,
        date: giftDate,
        summary,
        description,
        htmlDescription,
      });
      const r = await sendMail({
        to: giftRecipient, subject: summary,
        html: htmlDescription, text: description,
        replyTo: body.replyTo, icsContent: ics,
      });
      results.gift = { ok: true, sentTo: r.redirectedTo || giftRecipient, date: giftDate, testRedirect: r.redirectedTo || null };
    } catch (err: any) {
      const msg = err?.message || 'gift invite failed';
      console.error('[follow-ups] gift failed:', msg);
      results.gift = { ok: false, error: msg };
      errors.push(`gift: ${msg}`);
    }
  }

  // ── 3. Adrian placement follow-up (start + 100d) ──────────────────
  {
    const summary = `${candidate} Placement Follow-Up`;
    const intro   = `Follow up on the placement of ${candidate}${position ? ` (${position})` : ''} at ${bank}${market ? `, ${market}` : ''} — roughly 90 days after the thank-you.`;

    const description = [
      intro,
      '',
      'Check in on how the placement and the client relationship are tracking.',
      '',
      'Client stakeholders:',
      stakeholders.length > 0 ? stakeholders.map(contactLine).filter(Boolean).join('\n') : 'On file with the placement.',
    ].join('\n');

    const htmlDescription = [
      '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1F1F1C;line-height:1.55;max-width:560px;">',
      `<p>Follow up on the placement of <strong>${escapeHtml(candidate)}</strong>${position ? ` (${escapeHtml(position)})` : ''} at <strong>${escapeHtml(bank)}</strong>${market ? `, ${escapeHtml(market)}` : ''} — roughly 90 days after the thank-you.</p>`,
      '<p>Check in on how the placement and the client relationship are tracking.</p>',
      stakeholders.length > 0
        ? `<p><strong>Client stakeholders:</strong><br>${stakeholders.map((c) => escapeHtml(contactLine(c))).filter(Boolean).join('<br>')}</p>`
        : '<p><strong>Client stakeholders:</strong> on file with the placement.</p>',
      '</div>',
    ].join('\n');

    try {
      const { ics } = buildFollowUpInviteICS({
        uid: `ees-followup-placement-${body.invoiceId}@eggersesearch.com`,
        date: placementDate,
        summary,
        description,
        htmlDescription,
      });
      const r = await sendMail({
        to: giftRecipient, subject: summary,
        html: htmlDescription, text: description,
        replyTo: body.replyTo, icsContent: ics,
      });
      results.placement = { ok: true, sentTo: r.redirectedTo || giftRecipient, date: placementDate, testRedirect: r.redirectedTo || null };
    } catch (err: any) {
      const msg = err?.message || 'placement follow-up invite failed';
      console.error('[follow-ups] placement follow-up failed:', msg);
      results.placement = { ok: false, error: msg };
      errors.push(`placement: ${msg}`);
    }
  }

  const checkinOk   = !!(results.checkin as any)?.ok;
  const giftOk      = !!(results.gift as any)?.ok;
  const placementOk = !!(results.placement as any)?.ok;

  const dates = { checkin: checkinDate, gift: giftDate, placement: placementDate };

  // Every attempted send failed → 502 so the client surfaces a clear warning.
  if (!checkinOk && !giftOk && !placementOk && errors.length > 0) {
    return NextResponse.json({ ok: false, dates, results, error: errors.join('; ') }, { status: 502 });
  }
  return NextResponse.json({ ok: true, dates, results });
}