// app/api/email/calendar-invite/route.ts
// Sends the candidate's start-date calendar invite to Jason's Outlook,
// with the FULL invoice details inside the event body (so it's a single
// self-contained invite — no separate plain calendar email).
//
// On Graph (EMAIL_PROVIDER=graph): creates a NATIVE Outlook calendar
// event with Jason as an attendee. Graph emails him a proper meeting
// invitation that lands directly on his calendar — no .ics attachment,
// no "could not import to calendar" step.
//
// On SMTP: falls back to the ICS meeting-request email.
//
// Recipient defaults to jasone@eggersesearch.com (CALENDAR_INVITE_TO).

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

type Body = CalendarInviteInput & { htmlDetails?: string };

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
  const { ics, summary, description, startDateCompact } = buildStartDateInviteICS(body, attendee);

  // ISO date for the Graph event (YYYY-MM-DD)
  const isoStart = body.officialStartDate && /^\d{4}-\d{2}-\d{2}$/.test(body.officialStartDate)
    ? body.officialStartDate
    : `${startDateCompact.slice(0, 4)}-${startDateCompact.slice(4, 6)}-${startDateCompact.slice(6, 8)}`;

  // Event/email body: prefer the full invoice HTML, fall back to a
  // simple summary built from the description.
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
        subject:   summary,
        htmlBody,
        startDate: isoStart,
        invoiceId: body.invoiceId,
      });
      if (result.redirectedTo) {
        console.log(`[calendar-invite] TEST MODE — event attendee redirected to ${result.redirectedTo} (original: ${attendee})`);
      }
      return NextResponse.json({ ok: true, mode: 'graph-event', sentTo: result.sentTo, testRedirect: result.redirectedTo || null });
    }

    // SMTP fallback — ICS meeting request, details in the email body
    const result = await sendMail({
      to:         attendee,
      subject:    summary,
      html:       htmlBody,
      text:       description,
      icsContent: ics,
    });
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