// app/api/email/calendar-invite/route.ts
// Sends ONE combined message on approval: a calendar invite for the
// candidate's official start date, with the FULL invoice details in the
// body. Jason is the attendee (it lands on his calendar); Aaron, Adrian,
// and the recruiter(s) are CC'd so everyone gets the same single message.
// There is no separate invoice email.
//
// SMTP (Brevo / Office365): a real meeting-request email (text/calendar
// method=REQUEST) with the invoice HTML as the body and the others CC'd.
// Graph (EMAIL_PROVIDER=graph): a native Outlook event with Jason as the
// required attendee and the others as optional attendees.

import { NextRequest, NextResponse } from 'next/server';
import { getSession } from '@/lib/auth';
import {
  sendMail,
  buildStartDateInviteICS,
  getCalendarInviteRecipient,
  CalendarInviteInput,
} from '@/lib/mailer';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

type Body = CalendarInviteInput & {
  htmlDetails?: string;
  subject?:     string;
  cc?:          string[];
  replyTo?:     string;
};

export async function POST(request: NextRequest) {
  const session = getSession();
  if (!session) {
    return NextResponse.json({ error: 'Not authenticated.' }, { status: 401 });
  }
  if (session.role !== 'approver') {
    return NextResponse.json({ error: 'Only the approver can send calendar invites.' }, { status: 403 });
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

  // Recipients the approver chose to keep (already de-duped client-side, but
  // be defensive). The attendee is whose calendar the event lands on: keep the
  // configured default (Jason) when he's still included; if the approver
  // removed him, land it on the first remaining recipient instead, so a
  // removal of ANY recipient — including the default — actually takes effect.
  const provided = (body.cc || [])
    .map((s) => String(s).trim())
    .filter(Boolean)
    .filter((a, i, arr) => arr.findIndex((x) => x.toLowerCase() === a.toLowerCase()) === i);
  const def = getCalendarInviteRecipient();
  let attendee: string;
  if (provided.some((a) => a.toLowerCase() === def.toLowerCase())) {
    attendee = def;
  } else if (provided.length > 0) {
    attendee = provided[0];
  } else {
    attendee = def;
  }
  const cc = provided.filter((a) => a.toLowerCase() !== attendee.toLowerCase());
  const { ics, summary, description } = buildStartDateInviteICS(body, attendee, body.htmlDetails);

  // Subject: prefer the invoice subject, fall back to the event summary
  const subject = body.subject && body.subject.trim() ? body.subject.trim() : summary;

  // ISO date for the Graph event (YYYY-MM-DD)

  // Body: the full invoice HTML, or a simple summary fallback
  const htmlBody = body.htmlDetails && body.htmlDetails.trim().length > 0
    ? body.htmlDetails
    : [
        '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1F1F1C;line-height:1.55;max-width:560px;">',
        `<p>Official start date for <strong>${escapeHtml(body.candidateFullName || 'the candidate')}</strong> at <strong>${escapeHtml(body.institutionName || 'the client bank')}</strong>.</p>`,
        `<p style="white-space:pre-line;color:#444;">${escapeHtml(description)}</p>`,
        '</div>',
      ].join('\n');

  // Single meeting-request email — Mail.Send only, no Calendars permission.
  // Jason is the attendee (ICS), everyone else CC'd, invoice details in body.
  // Works identically on Graph sendMail and SMTP.
  try {
    const result = await sendMail({
      to:         attendee,
      cc,
      subject,
      html:       htmlBody,
      text:       description,
      replyTo:    body.replyTo,
      icsContent: ics,
    });
    if (result.redirectedTo) {
      console.log(`[calendar-invite] TEST MODE — redirected to ${result.redirectedTo} (original: ${attendee}, cc: ${cc.join(', ')})`);
    }
    return NextResponse.json({ ok: true, mode: 'ics', sentTo: result.redirectedTo || attendee, testRedirect: result.redirectedTo || null });

  } catch (err: any) {
    console.error('[email/calendar-invite] failed:', err?.message || err);
    return NextResponse.json({ error: err?.message || 'Calendar invite send failed.' }, { status: 500 });
  }
}

function escapeHtml(s: string): string {
  return String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}