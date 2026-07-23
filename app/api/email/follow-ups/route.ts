// app/api/email/follow-ups/route.ts
// Post-placement follow-up reminders for Adrian, fired from Approve & Send
// AFTER the start-date invoice/invite has already gone out. Each is a
// standalone calendar invite (PUBLISH ICS) dated relative to the candidate's
// official start date:
//
//   1. THANK-YOU  (start + 10d)  → Adrian (FOLLOWUP_TO).
//      Reminder to send a thank-you to the client stakeholders.
//   2. PLACEMENT  (start + 100d, i.e. ~90d after the thank-you) → Adrian.
//      "{Candidate} Placement Follow-Up" — check in on the placement /
//      client relationship.
//
// Offsets are overridable per request (thankYouOffsetDays /
// placementFollowUpOffsetDays); the placement default tracks thankYou + 90 so
// it stays "90 days after the thank-you" if the thank-you offset is changed.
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
  getFollowUpRecipient,
  addDaysISO,
} from '@/lib/mailer';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

interface Contact { name?: string; position?: string; email?: string; phone?: string; address?: string }

interface Body {
  invoiceId:                    string;
  candidateFullName?:           string;
  newPosition?:                 string;
  institutionName?:             string;
  bankLocationMarket?:          string;
  officialStartDate?:           string;   // ISO YYYY-MM-DD
  hiringOfficials?:             Contact[];
  apContact?:                   Contact;
  // Shared client mailing address (bank HQ). Used as the envelope address for
  // any stakeholder that doesn't have their own address on file, so the
  // recruiter can still mail the thank-you care of the client's office.
  bankMailingAddress?:          string;
  thankYouOffsetDays?:          number;    // Adrian thank-you (default 10)
  placementFollowUpOffsetDays?: number;    // Adrian placement follow-up (default thank-you + 90)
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

// Resolve the mailing address for a stakeholder: their own address if set,
// otherwise the shared bank mailing address (so the envelope can still be
// addressed care of the client's office).
function contactAddress(c: Contact, bankMailingAddress: string): string {
  return (c.address || '').trim() || (bankMailingAddress || '').trim();
}

// Plain-text block for one stakeholder: the "who (reach)" line, then an
// indented mailing address line when we have one — ready to copy onto an envelope.
function contactBlockText(c: Contact, bankMailingAddress: string): string {
  const head = contactLine(c);
  const addr = contactAddress(c, bankMailingAddress);
  return [head, addr ? `    ${addr}` : ''].filter(Boolean).join('\n');
}

// HTML block for one stakeholder: the "who (reach)" line, then the mailing
// address on its own muted line beneath it.
function contactBlockHtml(c: Contact, bankMailingAddress: string): string {
  const head = escapeHtml(contactLine(c));
  const addr = contactAddress(c, bankMailingAddress);
  if (!head && !addr) return '';
  return [
    head,
    addr ? `<span style="color:#6B6B66;">${escapeHtml(addr)}</span>` : '',
  ].filter(Boolean).join('<br>');
}

function hasAny(c?: Contact): boolean {
  return !!c && !!(c.name || c.email || c.phone || c.address);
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

  const thankYouOffset  = posInt(body.thankYouOffsetDays, 10);                  // Adrian thank-you
  const placementOffset = posInt(body.placementFollowUpOffsetDays, thankYouOffset + 90); // ~90d after thank-you

  const thankYouDate  = addDaysISO(start, thankYouOffset);
  const placementDate = addDaysISO(start, placementOffset);

  if (!thankYouDate || !placementDate) {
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
  const bankMailingAddress = (body.bankMailingAddress || '').trim();

  const hiring = (body.hiringOfficials || []).filter(hasAny);
  const ap     = hasAny(body.apContact) ? (body.apContact as Contact) : null;
  const stakeholders: Contact[] = [...hiring, ...(ap ? [ap] : [])];
  const recipient = getFollowUpRecipient();

  const results: Record<string, unknown> = {};
  const errors: string[] = [];

  // ── 1. Adrian client thank-you (start + 10d) ──────────────────────
  {
    const summary = `Client Thank-You: ${bank}`;
    const intro   = `Send a thank-you to the client stakeholders at ${bank}${market ? `, ${market}` : ''} following the placement of ${candidate}${position ? ` (${position})` : ''}.`;

    const description = [
      intro,
      '',
      'A marketing / relationship touch to keep the client warm.',
      '',
      'Client stakeholders (name, title, and mailing address for the thank-you):',
      stakeholders.length > 0
        ? stakeholders.map((c) => contactBlockText(c, bankMailingAddress)).filter(Boolean).join('\n\n')
        : 'On file with the placement.',
    ].join('\n');

    const htmlDescription = [
      '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1F1F1C;line-height:1.55;max-width:560px;">',
      `<p>Send a thank-you to the client stakeholders at <strong>${escapeHtml(bank)}</strong>${market ? `, ${escapeHtml(market)}` : ''} following the placement of <strong>${escapeHtml(candidate)}</strong>${position ? ` (${escapeHtml(position)})` : ''}.</p>`,
      '<p>A marketing / relationship touch to keep the client warm.</p>',
      stakeholders.length > 0
        ? `<p><strong>Client stakeholders</strong> (name, title, and mailing address for the thank-you):<br>${stakeholders.map((c) => contactBlockHtml(c, bankMailingAddress)).filter(Boolean).join('<br><br>')}</p>`
        : '<p><strong>Client stakeholders:</strong> on file with the placement.</p>',
      '</div>',
    ].join('\n');

    try {
      const { ics } = buildFollowUpInviteICS({
        uid: `ees-followup-thankyou-${body.invoiceId}@eggersesearch.com`,
        date: thankYouDate,
        summary,
        description,
        htmlDescription,
      });
      const r = await sendMail({
        to: recipient, subject: summary,
        html: htmlDescription, text: description,
        replyTo: body.replyTo, icsContent: ics,
      });
      results.thankYou = { ok: true, sentTo: r.redirectedTo || recipient, date: thankYouDate, testRedirect: r.redirectedTo || null };
    } catch (err: any) {
      const msg = err?.message || 'thank-you invite failed';
      console.error('[follow-ups] thank-you failed:', msg);
      results.thankYou = { ok: false, error: msg };
      errors.push(`thank-you: ${msg}`);
    }
  }

  // ── 2. Adrian placement follow-up (start + 100d) ──────────────────
  {
    const summary = `${candidate} Placement Follow-Up`;
    const intro   = `Follow up on the placement of ${candidate}${position ? ` (${position})` : ''} at ${bank}${market ? `, ${market}` : ''} — roughly 90 days after the thank-you.`;

    const description = [
      intro,
      '',
      'Check in on how the placement and the client relationship are tracking.',
      '',
      'Client stakeholders:',
      stakeholders.length > 0
        ? stakeholders.map((c) => contactBlockText(c, bankMailingAddress)).filter(Boolean).join('\n\n')
        : 'On file with the placement.',
    ].join('\n');

    const htmlDescription = [
      '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1F1F1C;line-height:1.55;max-width:560px;">',
      `<p>Follow up on the placement of <strong>${escapeHtml(candidate)}</strong>${position ? ` (${escapeHtml(position)})` : ''} at <strong>${escapeHtml(bank)}</strong>${market ? `, ${escapeHtml(market)}` : ''} — roughly 90 days after the thank-you.</p>`,
      '<p>Check in on how the placement and the client relationship are tracking.</p>',
      stakeholders.length > 0
        ? `<p><strong>Client stakeholders:</strong><br>${stakeholders.map((c) => contactBlockHtml(c, bankMailingAddress)).filter(Boolean).join('<br><br>')}</p>`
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
        to: recipient, subject: summary,
        html: htmlDescription, text: description,
        replyTo: body.replyTo, icsContent: ics,
      });
      results.placement = { ok: true, sentTo: r.redirectedTo || recipient, date: placementDate, testRedirect: r.redirectedTo || null };
    } catch (err: any) {
      const msg = err?.message || 'placement follow-up invite failed';
      console.error('[follow-ups] placement follow-up failed:', msg);
      results.placement = { ok: false, error: msg };
      errors.push(`placement: ${msg}`);
    }
  }

  const thankYouOk  = !!(results.thankYou as any)?.ok;
  const placementOk = !!(results.placement as any)?.ok;

  const dates = { thankYou: thankYouDate, placement: placementDate };

  // Both attempted sends failed → 502 so the client surfaces a clear warning.
  if (!thankYouOk && !placementOk && errors.length > 0) {
    return NextResponse.json({ ok: false, dates, results, error: errors.join('; ') }, { status: 502 });
  }
  return NextResponse.json({ ok: true, dates, results });
}