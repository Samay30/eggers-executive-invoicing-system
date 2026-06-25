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

  // 8:00–9:00 AM event on the start date, in a fixed tz (Eggers = Central)
  const tz = process.env.CALENDAR_TIMEZONE || 'Central Standard Time';
  const ymd = /^\d{4}-\d{2}-\d{2}$/.test(args.startDate)
    ? args.startDate
    : new Date().toISOString().split('T')[0];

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
      isAllDay:  false,
      start:     { dateTime: `${ymd}T08:00:00`, timeZone: tz },
      end:       { dateTime: `${ymd}T09:00:00`, timeZone: tz },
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
      contentType: 'text/calendar; method=PUBLISH; charset=UTF-8',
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

// RFC 5545 line folding: no content line may exceed 75 octets. Long lines
// are split with CRLF + a single leading space. Unfolded long lines are a
// common cause of "couldn't import calendar".
function icsFold(line: string): string {
  if (line.length <= 73) return line;
  const out: string[] = [];
  let i = 0;
  while (i < line.length) {
    out.push((i === 0 ? '' : ' ') + line.slice(i, i + 73));
    i += 73;
  }
  return out.join('\r\n');
}

// Strip HTML to readable plain text for the DESCRIPTION field.
function htmlToText(html: string): string {
  return String(html || '')
    .replace(/<style[\s\S]*?<\/style>/gi, '')
    .replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<\/(p|div|tr|h[1-6]|li)>/gi, '\n')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/td>/gi, '  ')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&#36;/g, '$')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .split('\n').map((l) => l.trim()).join('\n')
    .trim();
}

export function buildStartDateInviteICS(
  input: CalendarInviteInput,
  attendeeEmail: string,
  htmlDetails?: string,
): {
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
  const now     = toICSTimestamp(new Date());
  const uid     = `ees-placement-${input.invoiceId}@eggersesearch.com`;

  // Start-date event runs 8:00–9:00 AM in Eggers' timezone (Central).
  // A VTIMEZONE block makes the 8 AM local time unambiguous in Outlook,
  // Google, and Apple Calendar (with DST handled correctly).
  const tzid       = process.env.CALENDAR_TZID || 'America/Chicago';
  const startLocal = `${startDate}T080000`;
  const endLocal   = `${startDate}T090000`;

  const candidate = input.candidateFullName || 'Candidate';
  const bank      = input.institutionName   || 'Bank';
  const amountStr = input.invoiceAmount > 0 ? `$${Math.round(input.invoiceAmount).toLocaleString()}` : '';
  const summary   = `EES Placement: ${candidate} @ ${bank}`;

  // Full details inside the calendar entry: prefer the complete invoice
  // (converted to text), fall back to the short summary.
  const shortLines = [
    `Candidate: ${candidate}`,
    `New Position: ${input.newPosition || ''}`,
    `Institution: ${bank}`,
    input.bankLocationMarket ? `Location: ${input.bankLocationMarket}` : '',
    amountStr ? `Invoice Amount: ${amountStr}` : '',
    `Approved by: ${input.approvedBy || 'Adrian'}`,
  ].filter(Boolean);
  const fullText = htmlDetails && htmlDetails.trim()
    ? htmlToText(htmlDetails)
    : shortLines.join('\n');
  const description = fullText;

  // PUBLISH (not REQUEST): an importable calendar entry. REQUEST + self as
  // organizer/attendee is what triggered "couldn't import". No ORGANIZER/
  // ATTENDEE lines for the same reason.
  const rawLines = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Eggers Executive Search//Invoice Portal//EN',
    'CALSCALE:GREGORIAN',
    'METHOD:PUBLISH',
    // Central Time definition so the 8 AM start resolves correctly everywhere.
    'BEGIN:VTIMEZONE',
    `TZID:${tzid}`,
    'BEGIN:DAYLIGHT',
    'TZOFFSETFROM:-0600',
    'TZOFFSETTO:-0500',
    'TZNAME:CDT',
    'DTSTART:19700308T020000',
    'RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=2SU',
    'END:DAYLIGHT',
    'BEGIN:STANDARD',
    'TZOFFSETFROM:-0500',
    'TZOFFSETTO:-0600',
    'TZNAME:CST',
    'DTSTART:19701101T020000',
    'RRULE:FREQ=YEARLY;BYMONTH=11;BYDAY=1SU',
    'END:STANDARD',
    'END:VTIMEZONE',
    'BEGIN:VEVENT',
    `UID:${uid}`,
    'SEQUENCE:0',
    `DTSTAMP:${now}`,
    `DTSTART;TZID=${tzid}:${startLocal}`,
    `DTEND;TZID=${tzid}:${endLocal}`,
    `SUMMARY:${icsEscape(summary)}`,
    `DESCRIPTION:${icsEscape(description)}`,
  ];
  // HTML description for rich rendering in Outlook (folded too)
  if (htmlDetails && htmlDetails.trim()) {
    rawLines.push(`X-ALT-DESC;FMTTYPE=text/html:${icsEscape(htmlDetails)}`);
  }
  rawLines.push(
    'STATUS:CONFIRMED',
    'TRANSP:TRANSPARENT',
    'BEGIN:VALARM',
    'TRIGGER:-P1D',
    'ACTION:DISPLAY',
    `DESCRIPTION:Tomorrow: ${icsEscape(summary)}`,
    'END:VALARM',
    'END:VEVENT',
    'END:VCALENDAR',
  );

  return {
    ics: rawLines.map(icsFold).join('\r\n'),
    summary,
    description,
    startDateCompact: startDate,
  };
}
// ── Follow-up reminders (90-day check-in / client thank-you) ─────────
// Additive feature: a placement can schedule extra calendar reminders
// AFTER the start-date invite. This builder is a generalized clone of
// buildStartDateInviteICS — identical VTIMEZONE (Central, DST aware),
// fold/escape, 8:00–9:00 AM local window and 1-day alarm — but takes an
// arbitrary date, summary, description and UID. The original start-date
// invite (buildStartDateInviteICS) is intentionally left exactly as-is.

export interface FollowUpInviteInput {
  uid:              string;   // stable per (invoice, reminder type) → idempotent re-sends
  date:             string;   // ISO YYYY-MM-DD
  summary:          string;
  description:      string;   // plain-text body
  htmlDescription?: string;   // optional rich (X-ALT-DESC) body
}

export function buildFollowUpInviteICS(input: FollowUpInviteInput): { ics: string } {
  function toICSDate(iso: string): string {
    if (iso && /^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso.replace(/-/g, '');
    return new Date().toISOString().split('T')[0].replace(/-/g, '');
  }
  function toICSTimestamp(date: Date): string {
    return date.toISOString().replace(/[-:]/g, '').split('.')[0] + 'Z';
  }

  const day        = toICSDate(input.date);
  const now        = toICSTimestamp(new Date());
  const tzid       = process.env.CALENDAR_TZID || 'America/Chicago';
  const startLocal = `${day}T080000`;
  const endLocal   = `${day}T090000`;

  const rawLines = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Eggers Executive Search//Invoice Portal//EN',
    'CALSCALE:GREGORIAN',
    'METHOD:PUBLISH',
    'BEGIN:VTIMEZONE',
    `TZID:${tzid}`,
    'BEGIN:DAYLIGHT',
    'TZOFFSETFROM:-0600',
    'TZOFFSETTO:-0500',
    'TZNAME:CDT',
    'DTSTART:19700308T020000',
    'RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=2SU',
    'END:DAYLIGHT',
    'BEGIN:STANDARD',
    'TZOFFSETFROM:-0500',
    'TZOFFSETTO:-0600',
    'TZNAME:CST',
    'DTSTART:19701101T020000',
    'RRULE:FREQ=YEARLY;BYMONTH=11;BYDAY=1SU',
    'END:STANDARD',
    'END:VTIMEZONE',
    'BEGIN:VEVENT',
    `UID:${input.uid}`,
    'SEQUENCE:0',
    `DTSTAMP:${now}`,
    `DTSTART;TZID=${tzid}:${startLocal}`,
    `DTEND;TZID=${tzid}:${endLocal}`,
    `SUMMARY:${icsEscape(input.summary)}`,
    `DESCRIPTION:${icsEscape(input.description)}`,
  ];
  if (input.htmlDescription && input.htmlDescription.trim()) {
    rawLines.push(`X-ALT-DESC;FMTTYPE=text/html:${icsEscape(input.htmlDescription)}`);
  }
  rawLines.push(
    'STATUS:CONFIRMED',
    'TRANSP:TRANSPARENT',
    'BEGIN:VALARM',
    'TRIGGER:-P1D',
    'ACTION:DISPLAY',
    `DESCRIPTION:Tomorrow: ${icsEscape(input.summary)}`,
    'END:VALARM',
    'END:VEVENT',
    'END:VCALENDAR',
  );

  return { ics: rawLines.map(icsFold).join('\r\n') };
}

// Add N calendar days to an ISO YYYY-MM-DD date (UTC-safe, DST-agnostic for
// the date arithmetic). Returns null on malformed input so callers can skip.
export function addDaysISO(iso: string, days: number): string | null {
  if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return null;
  const d = new Date(`${iso}T00:00:00Z`);
  if (isNaN(d.getTime())) return null;
  d.setUTCDate(d.getUTCDate() + days);
  return d.toISOString().split('T')[0];
}

// Who receives the Adrian-facing follow-up reminders (thank-you + placement
// follow-up). Defaults to Adrian. Override with FOLLOWUP_TO.
// (EMAIL_TEST_RECIPIENT still redirects it.)
export function getFollowUpRecipient(): string {
  return (process.env.FOLLOWUP_TO || 'adrianr@eggersesearch.com').trim();
}