// lib/emailBuilder.ts
// Builds the candidate-placement invoice email body, subject, and
// recipient lists from a PlacementInvoice.
//
// EMAIL ROUTING — INTERNAL ONLY:
//   TO:  aaronr@eggersesearch.com  (Aaron Rider)
//   CC:  adrianr@eggersesearch.com  (Adrian Rider)
//   CC:  jasone@eggersesearch.com   (Jason Eggers — always CC'd by default)
//   CC:  the recruiter(s) on the placement
//   NO external emails — AP contact, hiring officials, bank contacts are NOT emailed

import {
  PlacementInvoice,
  RecipientEntry,
  RecruiterCommission,
  ClientInvoiceContact,
  YesNo,
} from './types';

// ── Internal recipients (always included) ───────────────────────────
// TO: Aaron (Managing Partner). CC: Adrian, Jason, and the recruiter(s)
// on the placement. Jason is also the attendee on the start-date
// calendar invite (which carries the full invoice details).
const TO_RECIPIENT  = { email: 'aaronr@eggersesearch.com',  name: 'Aaron Rider (Managing Partner)' };
const CC_RECIPIENTS = [
  { email: 'adrianr@eggersesearch.com', name: 'Adrian Rider' },
  { email: 'jasone@eggersesearch.com',  name: 'Jason Eggers' },
];

const INTERNAL_EMAILS = new Set([
  TO_RECIPIENT.email.toLowerCase(),
  ...CC_RECIPIENTS.map((r) => r.email.toLowerCase()),
]);

// ── Formatting helpers ───────────────────────────────────────────────
export function formatCurrency(amount: number): string {
  const n = Number(amount);
  if (!Number.isFinite(n) || n === 0) return '$0';
  const sign  = n < 0 ? '-' : '';
  const whole = Math.round(Math.abs(n));
  const withCommas = whole.toString().replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return `${sign}$${withCommas}`;
}

export function formatPercent(value: number): string {
  if (!Number.isFinite(value)) return '0%';
  const rounded = Math.round(value * 100) / 100;
  return `${rounded}%`;
}

export function formatDate(iso: string): string {
  if (!iso) return '';
  const m = iso.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) return `${m[2]}/${m[3]}/${m[1]}`;
  return iso;
}

function esc(s: string): string {
  if (s == null) return '';
  return String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function nl2br(s: string): string {
  return esc(s).replace(/\r?\n/g, '<br>');
}

// ── Client Invoice Information (manual entry) ────────────────────────
// Supplemental data the user types into the "Client Invoice Information"
// section. It is rendered into the email body / preview ONLY when the user
// has actually entered something, so invoices that don't use it look exactly
// as they did before (no regression). It never adds TO/CC recipients — the
// routing in buildRecipientList is untouched — it is body content only.

function yesNoLabel(v: YesNo): string {
  return v === 'yes' ? 'Yes' : v === 'no' ? 'No' : '';
}

function contactHasData(c?: ClientInvoiceContact): boolean {
  return !!c && !!(c.name || c.position || c.email || c.phone || c.invoiceCc);
}

// True when any field in the Client Invoice Information section is filled.
export function hasClientInvoiceInfo(inv: PlacementInvoice): boolean {
  const ci = inv.clientInvoiceInfo;
  if (!ci) return false;
  if (ci.firstPlacementWithClient) return true;
  const hq = ci.bankHeadquarters;
  if (hq && (hq.bankName || hq.address)) return true;
  const ap = ci.apBillingContact;
  if (ap && (ap.name || ap.address || ap.phone || ap.email)) return true;
  return (ci.hiringContacts || []).some(contactHasData);
}

// ── HTML rendering helpers for the section ───────────────────────────
function ciiRow(label: string, value: string): string {
  if (!value) return '';
  return `  <tr><td style="color:#666;padding-right:14px;vertical-align:top;">${esc(label)}:</td><td>${esc(value)}</td></tr>`;
}

function ciiTable(rows: string[]): string[] {
  const filled = rows.filter(Boolean);
  if (filled.length === 0) return [];
  return [
    '<table cellpadding="3" cellspacing="0" style="border-collapse:collapse;margin-left:18px;font-family:Arial,sans-serif;font-size:13px;">',
    ...filled,
    '</table>',
  ];
}

function ciiSubhead(title: string): string {
  return `<p style="margin:12px 0 2px 18px;font-size:12px;color:#1F4F8A;"><strong>${esc(title)}</strong></p>`;
}

function buildClientInvoiceInfoHtml(inv: PlacementInvoice): string[] {
  const ci = inv.clientInvoiceInfo;
  if (!ci || !hasClientInvoiceInfo(inv)) return [];

  const out: string[] = [];
  out.push('<p style="margin:18px 0 4px 0;"><strong>CLIENT INVOICE INFORMATION:</strong></p>');

  // 1st Placement with Client?
  const fp = yesNoLabel(ci.firstPlacementWithClient);
  out.push(...ciiTable([ciiRow('1st Placement with Client', fp)]));

  // Bank Headquarters (first-time clients)
  const hq = ci.bankHeadquarters;
  if (hq && (hq.bankName || hq.address)) {
    out.push(ciiSubhead('Bank Headquarters'));
    out.push(...ciiTable([
      ciiRow('Bank Name', hq.bankName),
      ciiRow('Address', hq.address),
    ]));
  }

  // Accounts Payable / Billing Contact
  const ap = ci.apBillingContact;
  if (ap && (ap.name || ap.address || ap.phone || ap.email)) {
    out.push(ciiSubhead('Accounts Payable / Billing Contact'));
    out.push(...ciiTable([
      ciiRow('Name', ap.name),
      ciiRow('Address', ap.address),
      ciiRow('Phone', ap.phone),
      ciiRow('Email', ap.email),
    ]));
  }

  // Hiring Official / HR Contacts 1–3
  (ci.hiringContacts || []).forEach((c, i) => {
    if (!contactHasData(c)) return;
    out.push(ciiSubhead(`Hiring Official / HR Contact ${i + 1}`));
    out.push(...ciiTable([
      ciiRow('Name', c.name),
      ciiRow('Position / Title', c.position),
      ciiRow('Address', c.address || ''),
      ciiRow('Email', c.email),
      ciiRow('Phone', c.phone),
      ciiRow('Invoice CC?', yesNoLabel(c.invoiceCc)),
    ]));
  });

  return out;
}

function buildClientInvoiceInfoText(inv: PlacementInvoice): string[] {
  const ci = inv.clientInvoiceInfo;
  if (!ci || !hasClientInvoiceInfo(inv)) return [];

  const out: string[] = ['', 'CLIENT INVOICE INFORMATION:'];
  const fp = yesNoLabel(ci.firstPlacementWithClient);
  if (fp) out.push(`  1st Placement with Client: ${fp}`);

  const hq = ci.bankHeadquarters;
  if (hq && (hq.bankName || hq.address)) {
    out.push('', '  Bank Headquarters:');
    if (hq.bankName) out.push(`    Bank Name: ${hq.bankName}`);
    if (hq.address)  out.push(`    Address:   ${hq.address}`);
  }

  const ap = ci.apBillingContact;
  if (ap && (ap.name || ap.address || ap.phone || ap.email)) {
    out.push('', '  Accounts Payable / Billing Contact:');
    if (ap.name)    out.push(`    Name:    ${ap.name}`);
    if (ap.address) out.push(`    Address: ${ap.address}`);
    if (ap.phone)   out.push(`    Phone:   ${ap.phone}`);
    if (ap.email)   out.push(`    Email:   ${ap.email}`);
  }

  (ci.hiringContacts || []).forEach((c, i) => {
    if (!contactHasData(c)) return;
    out.push('', `  Hiring Official / HR Contact ${i + 1}:`);
    if (c.name)     out.push(`    Name:            ${c.name}`);
    if (c.position) out.push(`    Position / Title: ${c.position}`);
    if (c.address)  out.push(`    Address:         ${c.address}`);
    if (c.email)    out.push(`    Email:           ${c.email}`);
    if (c.phone)    out.push(`    Phone:           ${c.phone}`);
    const cc = yesNoLabel(c.invoiceCc);
    if (cc)         out.push(`    Invoice CC?:     ${cc}`);
  });

  return out;
}

// ── Invoice amount + commission math ─────────────────────────────────
// The invoice total is DERIVED live, not read from a stored field:
//   contingent: total comp (salary [+ bonus]) × fee%  →  invoice total
//   retained:   the selected payment of the schedule
// Stored invoiceAmount is only a fallback when derivation yields nothing.

export function getContingentBreakdown(inv: PlacementInvoice): { totalCompensation: number; invoiceAmount: number } {
  const c = inv.contingent;
  if (!c) return { totalCompensation: 0, invoiceAmount: 0 };
  const base  = Number(c.baseSalary) || 0;
  const bonus = Number(c.year1Bonus) || 0;
  const totalCompensation = c.feeBasis === 'base_plus_bonus' ? base + bonus : base;
  const feeType = c.feeType ?? 'percentage';

  let invoiceAmount: number;
  if (feeType === 'flat') {
    // Fixed dollar amount. Fall back to a stored invoiceAmount so legacy
    // flat fees (saved before flatAmount existed) still render.
    invoiceAmount = Math.round(Number(c.flatAmount ?? c.invoiceAmount) || 0);
  } else if (feeType === 'hourly') {
    const rate    = Number(c.hourlyRate) || 0;
    const hours   = Number(c.hours) || 0;
    const derived = Math.round(rate * hours);
    invoiceAmount = derived > 0 ? derived : Math.round(Number(c.invoiceAmount) || 0);
  } else {
    const pct     = Number(c.contractFeePercent) || 0;
    const derived = Math.round(totalCompensation * (pct / 100));
    invoiceAmount = derived > 0 ? derived : Math.round(Number(c.invoiceAmount) || 0);
  }
  return { totalCompensation, invoiceAmount };
}

export function getInvoiceAmount(inv: PlacementInvoice): number {
  if (inv.contractType === 'retained') {
    const r = inv.retained;
    if (!r) return 0;
    const byPayment = r.thisInvoicePayment
      ? Number([0, r.payment1, r.payment2, r.payment3][r.thisInvoicePayment]) || 0
      : 0;
    return Math.round(byPayment > 0 ? byPayment : (Number(r.invoiceAmount) || 0));
  }
  // contingent — also covers unspecified contract type with comp data
  return getContingentBreakdown(inv).invoiceAmount;
}

// Per-recruiter dollar split of the invoice amount, plus totals.
// Row amounts are individually rounded and the total is the sum of the
// rounded rows, so the table is always internally consistent.
export function computeCommissionSplit(invoiceAmount: number, commissions: RecruiterCommission[]): {
  rows: Array<{ recruiterName: string; commissionPercent: number; amount: number }>;
  totalPercent: number;
  totalAmount: number;
} {
  const rows = commissions.map((c) => ({
    recruiterName:     c.recruiterName,
    commissionPercent: c.commissionPercent,
    amount:            Math.round(invoiceAmount * (c.commissionPercent / 100)),
  }));
  return {
    rows,
    totalPercent: rows.reduce((s, r) => s + r.commissionPercent, 0),
    totalAmount:  rows.reduce((s, r) => s + r.amount, 0),
  };
}

// ── Subject line ─────────────────────────────────────────────────────
export function buildSubject(inv: PlacementInvoice): string {
  const parts = [
    'EES Placement Invoice',
    inv.candidateFullName || 'Candidate',
    inv.newPosition       || 'Position',
    inv.institutionName   || 'Bank',
  ];
  return parts.join(' - ');
}

// ── Recipient routing — INTERNAL ONLY ────────────────────────────────
// TO:  Aaron
// CC:  Adrian + Jason + recruiter(s) from the placement
// No external emails (no AP contact, no hiring officials, no bank contacts)
export function buildRecipientList(inv: PlacementInvoice): RecipientEntry[] {
  const entries: RecipientEntry[] = [];

  // TO — Aaron
  entries.push({
    email:     TO_RECIPIENT.email,
    name:      TO_RECIPIENT.name,
    role:      'to_ap',       // reusing 'to_ap' role as the primary TO slot
    removable: false,
  });

  // CC — Adrian (and any other fixed internal CCs)
  for (const r of CC_RECIPIENTS) {
    entries.push({ email: r.email, name: r.name, role: 'cc_default', removable: false });
  }

  // CC — recruiter(s) on this placement (skip if already an internal email)
  for (const r of inv.recruiters) {
    if (r.email) {
      const key = r.email.trim().toLowerCase();
      if (!INTERNAL_EMAILS.has(key)) {
        entries.push({ email: r.email, name: r.name, role: 'cc_recruiter', removable: false });
      }
    }
  }

  // Deduplicate
  const seen = new Set<string>();
  return entries.filter((e) => {
    const key = e.email.trim().toLowerCase();
    if (!key || seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

export function splitToCc(entries: RecipientEntry[]): { to: string; cc: string[] } {
  const to = entries.find((e) => e.role === 'to_ap')?.email || '';
  const cc = entries
    .filter((e) => e.role !== 'to_ap')
    .map((e) => e.email.trim())
    .filter(Boolean);
  return { to, cc };
}

// ── HTML email body ──────────────────────────────────────────────────
export function buildHtmlBody(inv: PlacementInvoice, commissions?: RecruiterCommission[]): string {
  const lines: string[] = [];

  const candidate  = esc(inv.candidateFullName || '[Candidate Name]');
  const position   = esc(inv.newPosition       || '[Position]');
  const bankName   = esc(inv.institutionName   || '[Bank]');
  const market     = esc(inv.bankLocationMarket || '[City, State]');

  lines.push(
    `<p>Eggers Executive Search is pleased to submit this invoice for the successful placement of <strong>${candidate}</strong> as <strong>${position}</strong> with <strong>${bankName}</strong> in <strong>${market}</strong>.</p>`,
  );

  lines.push(
    '<div style="border-top:2px solid #1F4F8A;border-bottom:2px solid #1F4F8A;padding:10px 0;margin:16px 0;text-align:center;font-family:Arial,sans-serif;">',
    '  <div style="font-size:14px;font-weight:bold;color:#1F4F8A;letter-spacing:1px;">EGGERS EXECUTIVE SEARCH</div>',
    '  <div style="font-size:12px;color:#555;margin-top:2px;">Candidate Placement Invoice</div>',
    '</div>',
  );

  // Recruiters
  lines.push('<p style="margin:14px 0 4px 0;"><strong>RECRUITER(S):</strong></p>');
  if (inv.recruiters.length === 0) {
    lines.push('<p style="margin:0 0 12px 18px;">(none listed)</p>');
  } else {
    lines.push('<div style="margin:0 0 12px 18px;line-height:1.5;">');
    for (const r of inv.recruiters) {
      lines.push(`  ${esc(r.name)}<br>`);
      if (r.email) lines.push(`  <span style="color:#444;">${esc(r.email)}</span><br>`);
    }
    lines.push('</div>');
  }

  // Commission percentages (+ dollar split when an invoice amount exists)
  if (commissions && commissions.length > 0) {
    const commissionBase = getInvoiceAmount(inv);
    const split = computeCommissionSplit(commissionBase, commissions);
    lines.push('<p style="margin:14px 0 4px 0;"><strong>RECRUITER COMMISSION:</strong></p>');
    lines.push('<table cellpadding="3" cellspacing="0" style="border-collapse:collapse;margin-left:18px;font-family:Arial,sans-serif;font-size:13px;">');
    for (const r of split.rows) {
      const amountCell = commissionBase > 0
        ? `<td style="padding-left:14px;">${formatCurrency(r.amount)}</td>` : '';
      lines.push(`  <tr><td style="color:#666;padding-right:14px;">${esc(r.recruiterName)}:</td><td><strong>${r.commissionPercent}%</strong></td>${amountCell}</tr>`);
    }
    if (commissionBase > 0 && split.rows.length > 1) {
      lines.push(
        `  <tr><td colspan="3" style="border-top:1px solid #ccc;height:2px;"></td></tr>`,
        `  <tr><td style="color:#666;padding-right:14px;"><strong>Total:</strong></td><td><strong>${split.totalPercent}%</strong></td><td style="padding-left:14px;"><strong>${formatCurrency(split.totalAmount)}</strong></td></tr>`,
      );
    }
    lines.push('</table>');
  }

  // Candidate info
  lines.push('<p style="margin:14px 0 4px 0;"><strong>CANDIDATE INFORMATION:</strong></p>');
  lines.push('<table cellpadding="3" cellspacing="0" style="border-collapse:collapse;margin-left:18px;font-family:Arial,sans-serif;font-size:13px;">');
  const candidateRows: Array<[string, string, boolean]> = [
    ['Candidate Name',       inv.candidateFullName,     true],
    ['Previous Institution', inv.previousInstitution,   false],
    ['Previous Position',    inv.previousPosition,      false],
    ['Out of Building Date', formatDate(inv.outOfBuildingDate), false],
    ['New Institution',      inv.institutionName,       true],
    ['New Position',         inv.newPosition,           true],
    ['Location/Market',      inv.bankLocationMarket,    true],
  ];
  if (inv.specificBranchLocation) {
    candidateRows.push(['Branch/Office', inv.specificBranchLocation, false]);
  }
  candidateRows.push(['Official Start Date', formatDate(inv.officialStartDate), true]);
  for (const [label, value, bold] of candidateRows) {
    const valHtml = bold ? `<strong>${esc(value || '—')}</strong>` : esc(value || '—');
    lines.push(`  <tr><td style="color:#666;padding-right:14px;vertical-align:top;">${label}:</td><td>${valHtml}</td></tr>`);
  }
  lines.push('</table>');

  // Compensation
  lines.push('<p style="margin:18px 0 4px 0;"><strong>COMPENSATION &amp; FEE BREAKDOWN:</strong></p>');
  lines.push('<table cellpadding="3" cellspacing="0" style="border-collapse:collapse;margin-left:18px;font-family:Arial,sans-serif;font-size:13px;">');

  const contingentBreakdown = getContingentBreakdown(inv);
  const effectiveType = inv.contractType
    || (contingentBreakdown.totalCompensation > 0 ? 'contingent' : '');
  if (effectiveType === 'contingent') {
    const feeType = inv.contingent.feeType ?? 'percentage';
    lines.push(`  <tr><td style="color:#666;padding-right:14px;">Contract Type:</td><td>Contingent Placement Fee</td></tr>`);
    if (feeType === 'flat') {
      lines.push(
        `  <tr><td style="color:#666;padding-right:14px;">Fee Type:</td><td>Flat Fee</td></tr>`,
        `  <tr><td colspan="2" style="height:6px;"></td></tr>`,
        `  <tr><td style="color:#666;padding-right:14px;">Base Salary:</td><td>${formatCurrency(inv.contingent.baseSalary)}</td></tr>`,
        `  <tr><td style="color:#666;padding-right:14px;"><strong>Flat Fee:</strong></td><td><strong>${formatCurrency(Number(inv.contingent.flatAmount ?? inv.contingent.invoiceAmount) || 0)}</strong></td></tr>`,
      );
    } else if (feeType === 'hourly') {
      const rate  = Number(inv.contingent.hourlyRate) || 0;
      const hours = Number(inv.contingent.hours) || 0;
      lines.push(
        `  <tr><td style="color:#666;padding-right:14px;">Fee Type:</td><td>Hourly</td></tr>`,
        `  <tr><td style="color:#666;padding-right:14px;">Hourly Rate:</td><td>${formatCurrency(rate)}</td></tr>`,
        `  <tr><td style="color:#666;padding-right:14px;">Hours:</td><td>${hours}</td></tr>`,
        `  <tr><td colspan="2" style="height:6px;"></td></tr>`,
        `  <tr><td style="color:#666;padding-right:14px;"><strong>Fee (Rate × Hours):</strong></td><td><strong>${formatCurrency(rate * hours)}</strong></td></tr>`,
      );
    } else {
      const basisText = inv.contingent.feeBasis === 'base_plus_bonus'
        ? 'Base + Year 1 Bonus'
        : 'Base Salary Only';
      lines.push(
        `  <tr><td style="color:#666;padding-right:14px;">Fee Basis:</td><td>${esc(basisText)}</td></tr>`,
        `  <tr><td style="color:#666;padding-right:14px;">Contract Fee %:</td><td>${inv.contingent.contractFeePercent}%</td></tr>`,
        `  <tr><td colspan="2" style="height:6px;"></td></tr>`,
        `  <tr><td style="color:#666;padding-right:14px;">Base Salary:</td><td>${formatCurrency(inv.contingent.baseSalary)}</td></tr>`,
      );
      if (inv.contingent.feeBasis === 'base_plus_bonus') {
        lines.push(`  <tr><td style="color:#666;padding-right:14px;">Year 1 Bonus:</td><td>${formatCurrency(inv.contingent.year1Bonus)}</td></tr>`);
      }
      lines.push(
        `  <tr><td style="color:#666;padding-right:14px;"><strong>Total Compensation:</strong></td><td><strong>${formatCurrency(contingentBreakdown.totalCompensation)}</strong></td></tr>`,
      );
    }
  } else if (inv.contractType === 'retained') {
    lines.push(
      `  <tr><td style="color:#666;padding-right:14px;">Contract Type:</td><td>Retained Search</td></tr>`,
      `  <tr><td style="color:#666;padding-right:14px;">Total Retained Fee:</td><td>${formatCurrency(inv.retained.totalRetainedFee)}</td></tr>`,
      `  <tr><td colspan="2" style="height:6px;"></td></tr>`,
      `  <tr><td style="color:#666;padding-right:14px;vertical-align:top;">Payment Schedule:</td><td>`,
      `    • Payment 1 (Start): ${formatCurrency(inv.retained.payment1)}<br>`,
      `    • Payment 2 (Milestone): ${formatCurrency(inv.retained.payment2)}<br>`,
      `    • Payment 3 (Placement): ${formatCurrency(inv.retained.payment3)}`,
      `  </td></tr>`,
    );
    if (inv.retained.thisInvoicePayment) {
      lines.push(`  <tr><td style="color:#666;padding-right:14px;"><strong>This Invoice Represents:</strong></td><td><strong>Payment ${inv.retained.thisInvoicePayment}</strong></td></tr>`);
    }
  } else {
    lines.push(`  <tr><td colspan="2" style="color:#9F3232;">Contract type not specified</td></tr>`);
  }
  lines.push('</table>');

  // Client Invoice Information (only when the user has entered any of it) —
  // shown before the total so it reads as part of the billing detail.
  lines.push(...buildClientInvoiceInfoHtml(inv));

  const invoiceAmount = getInvoiceAmount(inv);

  lines.push(
    '<div style="border-top:3px double #1F4F8A;border-bottom:3px double #1F4F8A;padding:10px 0;margin:18px 0;text-align:center;font-family:Arial,sans-serif;">',
    `  <div style="font-size:13px;color:#555;">TOTAL INVOICE AMOUNT</div>`,
    `  <div style="font-size:22px;font-weight:bold;color:#1F4F8A;margin-top:4px;">${formatCurrency(invoiceAmount)}</div>`,
    '</div>',
  );

  if (inv.notes && inv.notes.trim()) {
    lines.push('<p style="margin:14px 0 4px 0;"><strong>NOTES:</strong></p>');
    lines.push(`<p style="margin:0 0 12px 18px;">${nl2br(inv.notes.trim())}</p>`);
  }

  lines.push(
    '<p><strong>Eggers Executive Search</strong><br>',
    '<a href="https://www.eggersexecutivesearch.com" style="color:#1F4F8A;">www.eggersexecutivesearch.com</a></p>',
  );

  return [
    '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1F1F1C;line-height:1.55;max-width:680px;">',
    ...lines,
    '</div>',
  ].join('\n');
}

// ── Plaintext fallback ───────────────────────────────────────────────
export function buildPlainTextBody(inv: PlacementInvoice, commissions?: RecruiterCommission[]): string {
  const lines: string[] = [];
  const candidate = inv.candidateFullName || '[Candidate Name]';
  const position  = inv.newPosition       || '[Position]';
  const bankName  = inv.institutionName   || '[Bank]';
  const market    = inv.bankLocationMarket || '[City, State]';

  lines.push(
    `Eggers Executive Search is pleased to submit this invoice for the successful placement of ${candidate} as ${position} with ${bankName} in ${market}.`,
    '',
    '━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━',
    '    EGGERS EXECUTIVE SEARCH',
    '    Candidate Placement Invoice',
    '━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━',
    '',
    'RECRUITER(S):',
  );
  if (inv.recruiters.length === 0) {
    lines.push('  (none listed)');
  } else {
    for (const r of inv.recruiters) {
      lines.push(`  ${r.name}`);
      if (r.email) lines.push(`  ${r.email}`);
    }
  }

  if (commissions && commissions.length > 0) {
    const commissionBase = getInvoiceAmount(inv);
    const split = computeCommissionSplit(commissionBase, commissions);
    lines.push('', 'RECRUITER COMMISSION:');
    for (const r of split.rows) {
      lines.push(`  ${r.recruiterName}: ${r.commissionPercent}%${commissionBase > 0 ? ` — ${formatCurrency(r.amount)}` : ''}`);
    }
    if (commissionBase > 0 && split.rows.length > 1) {
      lines.push(`  Total: ${split.totalPercent}% — ${formatCurrency(split.totalAmount)}`);
    }
  }

  lines.push(
    '',
    'CANDIDATE INFORMATION:',
    `  Candidate Name:        ${inv.candidateFullName || '—'}`,
    `  Previous Institution:  ${inv.previousInstitution || '—'}`,
    `  Previous Position:     ${inv.previousPosition || '—'}`,
    `  Out of Building Date:  ${formatDate(inv.outOfBuildingDate) || '—'}`,
    `  New Institution:       ${inv.institutionName || '—'}`,
    `  New Position:          ${inv.newPosition || '—'}`,
    `  Location/Market:       ${inv.bankLocationMarket || '—'}`,
  );
  if (inv.specificBranchLocation) {
    lines.push(`  Branch/Office:         ${inv.specificBranchLocation}`);
  }
  lines.push(`  Official Start Date:   ${formatDate(inv.officialStartDate) || '—'}`);

  lines.push('', 'COMPENSATION & FEE BREAKDOWN:', '');
  const ptBreakdown = getContingentBreakdown(inv);
  const ptType = inv.contractType || (ptBreakdown.totalCompensation > 0 ? 'contingent' : '');
  if (ptType === 'contingent') {
    const feeType = inv.contingent.feeType ?? 'percentage';
    lines.push(`  Contract Type:         Contingent Placement Fee`);
    if (feeType === 'flat') {
      lines.push(
        `  Fee Type:              Flat Fee`,
        '',
        `  Base Salary:           ${formatCurrency(inv.contingent.baseSalary)}`,
        `  Flat Fee:              ${formatCurrency(Number(inv.contingent.flatAmount ?? inv.contingent.invoiceAmount) || 0)}`,
      );
    } else if (feeType === 'hourly') {
      const rate  = Number(inv.contingent.hourlyRate) || 0;
      const hours = Number(inv.contingent.hours) || 0;
      lines.push(
        `  Fee Type:              Hourly`,
        `  Hourly Rate:           ${formatCurrency(rate)}`,
        `  Hours:                 ${hours}`,
        '',
        `  Fee (Rate × Hours):    ${formatCurrency(rate * hours)}`,
      );
    } else {
      const basisText = inv.contingent.feeBasis === 'base_plus_bonus'
        ? 'Base + Year 1 Bonus' : 'Base Salary Only';
      lines.push(
        `  Fee Basis:             ${basisText}`,
        `  Contract Fee %:        ${inv.contingent.contractFeePercent}%`,
        '',
        `  Base Salary:           ${formatCurrency(inv.contingent.baseSalary)}`,
      );
      if (inv.contingent.feeBasis === 'base_plus_bonus') {
        lines.push(`  Year 1 Bonus:          ${formatCurrency(inv.contingent.year1Bonus)}`);
      }
      lines.push(`  Total Compensation:    ${formatCurrency(ptBreakdown.totalCompensation)}`);
    }
  } else if (inv.contractType === 'retained') {
    lines.push(
      `  Contract Type:         Retained Search`,
      `  Total Retained Fee:    ${formatCurrency(inv.retained.totalRetainedFee)}`,
      '',
      '  Payment Schedule:',
      `    • Payment 1 (Start):     ${formatCurrency(inv.retained.payment1)}`,
      `    • Payment 2 (Milestone): ${formatCurrency(inv.retained.payment2)}`,
      `    • Payment 3 (Placement): ${formatCurrency(inv.retained.payment3)}`,
    );
    if (inv.retained.thisInvoicePayment) {
      lines.push('', `  This Invoice Represents: Payment ${inv.retained.thisInvoicePayment}`);
    }
  }

  const invoiceAmount = getInvoiceAmount(inv);

  // Client Invoice Information (only when the user has entered any of it) —
  // shown before the total so it reads as part of the billing detail.
  lines.push(...buildClientInvoiceInfoText(inv));

  lines.push(
    '',
    '═══════════════════════════════════════',
    `TOTAL INVOICE AMOUNT:    ${formatCurrency(invoiceAmount)}`,
    '═══════════════════════════════════════',
  );

  if (inv.notes && inv.notes.trim()) {
    lines.push('', 'NOTES:', `  ${inv.notes.trim()}`);
  }

  lines.push(
    '',
    'Eggers Executive Search',
    'www.eggersexecutivesearch.com',
  );

  return lines.join('\n');
}

// ── Convenience wrapper ──────────────────────────────────────────────
export function buildEmail(inv: PlacementInvoice, commissions?: RecruiterCommission[]) {
  const recipients = buildRecipientList(inv);
  const { to, cc } = splitToCc(recipients);
  return {
    subject:       buildSubject(inv),
    toEmail:       to,
    ccEmails:      cc,
    htmlBody:      buildHtmlBody(inv, commissions),
    plainTextBody: buildPlainTextBody(inv, commissions),
    recipients,
  };
}