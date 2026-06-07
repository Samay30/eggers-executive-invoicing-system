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

export async function sendMail(args: SendArgs): Promise<{ messageId: string; redirectedTo?: string }> {
  const transporter = getTransporter();

  let to = args.to;
  let cc = (args.cc || []).filter(Boolean);
  let subject = args.subject;
  const headers: Record<string, string> = {};
  let redirectedTo: string | undefined;

  const testRecipient = (process.env.EMAIL_TEST_RECIPIENT || '').trim();
  if (testRecipient) {
    headers['X-Original-Recipients'] = [to, ...cc].join(', ');
    to = testRecipient;
    cc = [];
    subject = `[TEST] ${subject}`;
    redirectedTo = testRecipient;
  }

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
  return (process.env.CALENDAR_INVITE_TO || 'jason@eggersexecutivesearch.com').trim();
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