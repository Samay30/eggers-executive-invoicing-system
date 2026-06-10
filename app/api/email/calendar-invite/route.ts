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
  createCalendarEvent,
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

  const attendee = getCalendarInviteRecipient();
  const cc = (body.cc || []).filter(Boolean).filter((a) => a.toLowerCase() !== attendee.toLowerCase());
  const { ics, summary, description, startDateCompact } = buildStartDateInviteICS(body, attendee);

  // Subject: prefer the invoice subject, fall back to the event summary
  const subject = body.subject && body.subject.trim() ? body.subject.trim() : summary;

  // ISO date for the Graph event (YYYY-MM-DD)
  const isoStart = body.officialStartDate && /^\d{4}-\d{2}-\d{2}$/.test(body.officialStartDate)
    ? body.officialStartDate
    : `${startDateCompact.slice(0, 4)}-${startDateCompact.slice(4, 6)}-${startDateCompact.slice(6, 8)}`;

  // Body: the full invoice HTML, or a simple summary fallback
  const htmlBody = body.htmlDetails && body.htmlDetails.trim().length > 0
    ? body.htmlDetails
    : [
        '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1F1F1C;line-height:1.55;max-width:560px;">',
        `<p>Official start date for <strong>${escapeHtml(body.candidateFullName || 'the candidate')}</strong> at <strong>${escapeHtml(body.institutionName || 'the client bank')}</strong>.</p>`,
        `<p style="white-space:pre-line;color:#444;">${escapeHtml(description)}</p>`,
        '</div>',
      ].join('\n');

  const useGraph = (process.env.EMAIL_PROVIDER || '').toLowerCase() === 'graph';

  try {
    if (useGraph) {
      const result = await createCalendarEvent({
        attendee,
        optionalAttendees: cc,
        subject,
        htmlBody,
        startDate: isoStart,
        invoiceId: body.invoiceId,
      });
      if (result.redirectedTo) {
        console.log(`[calendar-invite] TEST MODE — event redirected to ${result.redirectedTo} (original: ${attendee}, cc: ${cc.join(', ')})`);
      }
      return NextResponse.json({ ok: true, mode: 'graph-event', sentTo: result.sentTo, testRedirect: result.redirectedTo || null });
    }

    // SMTP — single meeting-request email, full details in body, others CC'd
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
    return NextResponse.json({ ok: true, mode: 'smtp-ics', sentTo: result.redirectedTo || attendee, testRedirect: result.redirectedTo || null });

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