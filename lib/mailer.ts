// lib/mailer.ts
// Server-side SMTP email sending via Nodemailer.
// Replaces client-side EmailJS — no per-month send limits, credentials
// never exposed to the browser.
//
// ENV VARS (server-side only, no NEXT_PUBLIC_ prefix):
//   SMTP_HOST              e.g. smtp.office365.com
//   SMTP_PORT              587 (STARTTLS) or 465 (implicit TLS)
//   SMTP_USER              mailbox to authenticate as
//   SMTP_PASSWORD          mailbox password / app password
//   SMTP_FROM              e.g. "Eggers Invoicing" <invoices@eggersesearch.com>
//                          (defaults to SMTP_USER if unset)
//   EMAIL_TEST_RECIPIENT   OPTIONAL. If set, ALL outbound mail (TO + CC) is
//                          redirected to this single address and the subject
//                          is prefixed with [TEST]. Original recipients are
//                          noted in an X-Original-Recipients header. Use this
//                          to test the full flow end-to-end without emailing
//                          Adrian / Aaron / Jason.
//   CALENDAR_INVITE_TO     OPTIONAL. Who receives the start-date calendar
//                          invite on approval. Defaults to Jason.

import nodemailer from 'nodemailer';
import { getAccessToken } from '@/lib/graph';

// ── Transport (created once per server instance) ─────────────────────
let _transporter: nodemailer.Transporter | null = null;

export function getTransporter(): nodemailer.Transporter {
  if (_transporter) return _transporter;
  const host = process.env.SMTP_HOST;
  const port = Number(process.env.SMTP_PORT || 587);
  if (!host || !process.env.SMTP_USER || !process.env.SMTP_PASSWORD) {
    throw new Error('SMTP is not configured. Set SMTP_HOST, SMTP_PORT, SMTP_USER, SMTP_PASSWORD (and optionally SMTP_FROM).');
  }
  _transporter = nodemailer.createTransport({
    host,
    port,
    secure: port === 465, // 465 = implicit TLS; 587 = STARTTLS
    auth: {
      user: process.env.SMTP_USER,
      pass: process.env.SMTP_PASSWORD,
    },
  });
  return _transporter;
}

export function getFromAddress(): string {
  return process.env.SMTP_FROM || process.env.SMTP_USER || '';
}

// Extract the bare email address out of `"Name" <addr@x.com>` or `addr@x.com`
export function bareAddress(addr: string): string {
  const m = addr.match(/<([^>]+)>/);
  return (m ? m[1] : addr).trim();
}

// ── Core send (with test-mode redirect) ──────────────────────────────
export interface SendArgs {
  to:        string;
  cc?:       string[];
  subject:   string;
  html?:     string;
  text?:     string;
  replyTo?:  string;
  // When provided, the message is sent as a calendar meeting request
  // (text/calendar; method=REQUEST) so Outlook places it on the calendar.
  icsContent?: string;
}

// Provider selection:
//   EMAIL_PROVIDER=graph  → Microsoft Graph sendMail (recommended; not
//                           affected by security defaults / SMTP AUTH).
//                           Requires the Graph app to have the Mail.Send
//                           APPLICATION permission with admin consent, and
//                           GRAPH_MAIL_SENDER set to the sending mailbox UPN.
//   EMAIL_PROVIDER=smtp   → Nodemailer over SMTP (default if unset).
function useGraph(): boolean {
  return (process.env.EMAIL_PROVIDER || '').toLowerCase() === 'graph';
}

export async function sendMail(args: SendArgs): Promise<{ messageId: string; redirectedTo?: string }> {
  let to = args.to;
  let cc = (args.cc || []).filter(Boolean);
  let subject = args.subject;
  let originalRecipients: string | undefined;
  let redirectedTo: string | undefined;

  const testRecipient = (process.env.EMAIL_TEST_RECIPIENT || '').trim();
  if (testRecipient) {
    originalRecipients = [to, ...cc].join(', ');
    to = testRecipient;
    cc = [];
    subject = `[TEST] ${subject}`;
    redirectedTo = testRecipient;
  }

  if (useGraph()) {
    const messageId = await sendViaGraph({ ...args, to, cc, subject, originalRecipients });
    return { messageId, redirectedTo };
  }

  // ── SMTP (Nodemailer) ──
  const transporter = getTransporter();
  const headers: Record<string, string> = {};
  if (originalRecipients) headers['X-Original-Recipients'] = originalRecipients;

  const info = await transporter.sendMail({
    from: getFromAddress(),
    to,
    cc: cc.length > 0 ? cc : undefined,
    subject,
    html: args.html,
    text: args.text,
    replyTo: args.replyTo || undefined,
    headers,
    ...(args.icsContent
      ? { icalEvent: { method: 'REQUEST', content: args.icsContent } }
      : {}),
  });

  return { messageId: info.messageId, redirectedTo };
}

// ── Microsoft Graph calendar event ───────────────────────────────────
// Creates a real Outlook calendar event with the recipient as an
// attendee. Graph then sends them a native meeting invitation that
// lands on their calendar with Accept/Decline — no .ics attachment and
// no "import to calendar" step (which is what was failing before).
// The event body carries the full invoice details (HTML).
export async function createCalendarEvent(args: {
  attendee:   string;   // who the invite goes to (e.g. Jason)
  optionalAttendees?: string[]; // CC'd recipients (Aaron, Adrian, recruiters)
  subject:    string;
  htmlBody:   string;   // full invoice details
  startDate:  string;   // ISO YYYY-MM-DD (all-day)
  invoiceId:  string;   // for idempotency
}): Promise<{ ok: true; sentTo: string; redirectedTo?: string }> {
  const sender = (process.env.GRAPH_MAIL_SENDER || bareAddress(getFromAddress())).trim();
  if (!sender) throw new Error('GRAPH_MAIL_SENDER not set (mailbox UPN to create the event on).');

  // Test-mode: redirect the attendee to the test recipient, drop CC'd
  let attendee = args.attendee;
  let optional = args.optionalAttendees || [];
  let redirectedTo: string | undefined;
  const testRecipient = (process.env.EMAIL_TEST_RECIPIENT || '').trim();
  if (testRecipient) { attendee = testRecipient; optional = []; redirectedTo = testRecipient; }

  // All-day event: midnight-to-next-midnight in a fixed tz (Eggers = Central)
  const tz = process.env.CALENDAR_TIMEZONE || 'Central Standard Time';
  const ymd = /^\d{4}-\d{2}-\d{2}$/.test(args.startDate)
    ? args.startDate
    : new Date().toISOString().split('T')[0];
  const next = new Date(`${ymd}T00:00:00Z`);
  next.setUTCDate(next.getUTCDate() + 1);
  const endYmd = next.toISOString().split('T')[0];

  const token = await getAccessToken();
  const attendees: Array<Record<string, unknown>> = [
    { emailAddress: { address: bareAddress(attendee) }, type: 'required' },
    ...optional.map((e) => ({ emailAddress: { address: bareAddress(e) }, type: 'optional' })),
  ];
  const res = await fetch(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(sender)}/events`, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
      // Prevents duplicate events if the approve action is retried
      'Idempotency-Key': `ees-placement-${args.invoiceId}`,
    },
    body: JSON.stringify({
      subject:   args.subject,
      body:      { contentType: 'HTML', content: args.htmlBody },
      isAllDay:  true,
      start:     { dateTime: `${ymd}T00:00:00`,    timeZone: tz },
      end:       { dateTime: `${endYmd}T00:00:00`, timeZone: tz },
      attendees,
      reminderMinutesBeforeStart: 1440,
      transactionId: `ees-placement-${args.invoiceId}`,
    }),
  });

  if (!res.ok) {
    const detail = await res.text().catch(() => '');
    // The event was already created on a prior attempt (same transactionId).
    // That's success, not failure — don't create a duplicate, don't error.
    if (res.status === 409 || /TransactionId|already been used|existingEventId/i.test(detail)) {
      return { ok: true, sentTo: attendee, redirectedTo };
    }
    throw new Error(`Graph create event failed ${res.status}: ${detail.slice(0, 300)}`);
  }
  return { ok: true, sentTo: attendee, redirectedTo };
}

// ── Microsoft Graph sendMail ──────────────────────────────────────────
async function sendViaGraph(args: SendArgs & {
  to: string; cc: string[]; subject: string; originalRecipients?: string;
}): Promise<string> {
  const sender = (process.env.GRAPH_MAIL_SENDER || bareAddress(getFromAddress())).trim();
  if (!sender) throw new Error('GRAPH_MAIL_SENDER not set (mailbox UPN to send from).');

  const token = await getAccessToken();

  const toRecipients = [args.to].filter(Boolean).map((e) => ({ emailAddress: { address: bareAddress(e) } }));
  const ccRecipients = args.cc.map((e) => ({ emailAddress: { address: bareAddress(e) } }));

  const message: Record<string, unknown> = {
    subject: args.subject,
    body: { contentType: 'HTML', content: args.html ?? args.text ?? '' },
    toRecipients,
    ...(ccRecipients.length > 0 ? { ccRecipients } : {}),
    ...(args.replyTo ? { replyTo: [{ emailAddress: { address: bareAddress(args.replyTo) } }] } : {}),
  };

  // X-Original-Recipients (test mode) as an internet message header
  if (args.originalRecipients) {
    message.internetMessageHeaders = [{ name: 'X-Original-Recipients', value: args.originalRecipients.slice(0, 998) }];
  }

  // Calendar invite — attach the ICS as a text/calendar REQUEST so Outlook
  // renders it as a meeting and places it on the recipient's calendar.
  if (args.icsContent) {
    message.attachments = [{
      '@odata.type': '#microsoft.graph.fileAttachment',
      name: 'invite.ics',
      contentType: 'text/calendar; method=REQUEST; charset=UTF-8',
      contentBytes: Buffer.from(args.icsContent, 'utf-8').toString('base64'),
    }];
  }

  const res = await fetch(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(sender)}/sendMail`, {
    method: 'POST',
    headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
    body: JSON.stringify({ message, saveToSentItems: true }),
  });

  if (!res.ok) {
    const detail = await res.text().catch(() => '');
    throw new Error(`Graph sendMail failed ${res.status}: ${detail.slice(0, 300)}`);
  }
  // Graph sendMail returns 202 Accepted with no body / message id
  return `graph-${Date.now()}`;
}

// ── Outlook calendar invite (ICS, method=REQUEST) ────────────────────
// This mirrors the event content of the old client-side
// generateAndDownloadICS(), but adds ORGANIZER + ATTENDEE lines and is
// delivered as a meeting REQUEST so Outlook shows it on the recipient's
// calendar (as a tentative meeting they can Accept) instead of being a
// file download that opens in Apple Calendar.

export interface CalendarInviteInput {
  invoiceId:          string;
  candidateFullName:  string;
  newPosition:        string;
  institutionName:    string;
  bankLocationMarket: string;
  officialStartDate:  string;  // ISO YYYY-MM-DD
  approvedBy:         string;
  invoiceAmount:      number;
}

export function getCalendarInviteRecipient(): string {
  return (process.env.CALENDAR_INVITE_TO || 'jasone@eggersesearch.com').trim();
}

function icsEscape(s: string): string {
  return String(s || '')
    .replace(/\\/g, '\\\\')
    .replace(/;/g, '\\;')
    .replace(/,/g, '\\,')
    .replace(/\r?\n/g, '\\n');
}

export function buildStartDateInviteICS(input: CalendarInviteInput, attendeeEmail: string): {
  ics: string;
  summary: string;
  description: string;
  startDateCompact: string;
} {
  function toICSDate(iso: string): string {
    if (iso && /^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso.replace(/-/g, '');
    return new Date().toISOString().split('T')[0].replace(/-/g, '');
  }
  function toICSTimestamp(date: Date): string {
    return date.toISOString().replace(/[-:]/g, '').split('.')[0] + 'Z';
  }

  const startDate  = toICSDate(input.officialStartDate);
  const endDateObj = new Date(
    parseInt(startDate.slice(0, 4)),
    parseInt(startDate.slice(4, 6)) - 1,
    parseInt(startDate.slice(6, 8)) + 1
  );
  const endDate = `${endDateObj.getFullYear()}${String(endDateObj.getMonth() + 1).padStart(2, '0')}${String(endDateObj.getDate()).padStart(2, '0')}`;
  const now     = toICSTimestamp(new Date());
  // Stable UID per invoice — re-approving updates the same event instead
  // of creating duplicates on the calendar.
  const uid     = `ees-placement-${input.invoiceId}@eggersesearch.com`;

  const candidate = input.candidateFullName || 'Candidate';
  const bank      = input.institutionName   || 'Bank';
  const amountStr = input.invoiceAmount > 0 ? `$${Math.round(input.invoiceAmount).toLocaleString()}` : '';
  const summary   = `EES Placement: ${candidate} @ ${bank}`;
  const descLines = [
    `Candidate: ${candidate}`,
    `New Position: ${input.newPosition || ''}`,
    `Institution: ${bank}`,
    input.bankLocationMarket ? `Location: ${input.bankLocationMarket}` : '',
    amountStr ? `Invoice Amount: ${amountStr}` : '',
    `Approved by: ${input.approvedBy || 'Adrian'}`,
  ].filter(Boolean);
  const description = descLines.join('\n');

  const organizerEmail = bareAddress(getFromAddress());

  const icsLines = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Eggers Executive Search//Invoice Portal//EN',
    'CALSCALE:GREGORIAN',
    'METHOD:REQUEST',
    'BEGIN:VEVENT',
    `UID:${uid}`,
    'SEQUENCE:0',
    `DTSTAMP:${now}`,
    `DTSTART;VALUE=DATE:${startDate}`,
    `DTEND;VALUE=DATE:${endDate}`,
    `SUMMARY:${icsEscape(summary)}`,
    `DESCRIPTION:${icsEscape(description)}`,
    `ORGANIZER;CN=Eggers Invoicing:mailto:${organizerEmail}`,
    `ATTENDEE;CN=${icsEscape(attendeeEmail)};ROLE=REQ-PARTICIPANT;PARTSTAT=NEEDS-ACTION;RSVP=TRUE:mailto:${attendeeEmail}`,
    'STATUS:CONFIRMED',
    'TRANSP:TRANSPARENT',
    'BEGIN:VALARM',
    'TRIGGER:-P1D',
    'ACTION:DISPLAY',
    `DESCRIPTION:Tomorrow: ${icsEscape(summary)}`,
    'END:VALARM',
    'END:VEVENT',
    'END:VCALENDAR',
  ];

  return {
    ics: icsLines.join('\r\n'),
    summary,
    description,
    startDateCompact: startDate,
  };
}