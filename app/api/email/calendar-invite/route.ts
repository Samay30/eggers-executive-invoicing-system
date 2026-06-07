// app/api/email/calendar-invite/route.ts
// Sends a calendar meeting request (ICS, method=REQUEST) to Jason's
// Outlook for the candidate's official start date. Called by the
// approver UI right after the invoice email goes out.
//
// Because the ICS is delivered as a text/calendar meeting REQUEST with
// ORGANIZER + ATTENDEE set, Outlook places it directly on the
// recipient's calendar (tentative, with Accept/Decline buttons) —
// no .ics file download, nothing opening in Apple Calendar.
//
// Recipient defaults to jason@eggersexecutivesearch.com and can be
// overridden with the CALENDAR_INVITE_TO env var.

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

export async function POST(request: NextRequest) {
  const session = getSession();
  if (!session) {
    return NextResponse.json({ error: 'Not authenticated.' }, { status: 401 });
  }
  if (session.role !== 'approver') {
    return NextResponse.json({ error: 'Only the approver can send calendar invites.' }, { status: 403 });
  }

  let body: CalendarInviteInput;
  try {
    body = await request.json();
  } catch {
    return NextResponse.json({ error: 'Invalid request body.' }, { status: 400 });
  }

  if (!body.invoiceId) {
    return NextResponse.json({ error: 'Missing invoiceId.' }, { status: 400 });
  }

  const attendee = getCalendarInviteRecipient();
  const { ics, summary, description } = buildStartDateInviteICS(body, attendee);

  // Simple body shown beneath the meeting details in Outlook.
  const htmlBody = [
    '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1F1F1C;line-height:1.55;max-width:560px;">',
    `<p>Calendar reminder for the official start date of <strong>${escapeHtml(body.candidateFullName || 'the candidate')}</strong> at <strong>${escapeHtml(body.institutionName || 'the client bank')}</strong>.</p>`,
    `<p style="white-space:pre-line;color:#444;">${escapeHtml(description)}</p>`,
    '<p><strong>Eggers Executive Search</strong><br>',
    '<a href="https://www.eggersexecutivesearch.com" style="color:#1F4F8A;">www.eggersexecutivesearch.com</a></p>',
    '</div>',
  ].join('\n');

  try {
    const result = await sendMail({
      to:         attendee,
      subject:    summary,
      html:       htmlBody,
      text:       description,
      icsContent: ics,
    });
    if (result.redirectedTo) {
      console.log(`[email/calendar-invite] TEST MODE — redirected to ${result.redirectedTo} (original: ${attendee})`);
    }
    return NextResponse.json({ ok: true, sentTo: result.redirectedTo || attendee, testRedirect: result.redirectedTo || null });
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