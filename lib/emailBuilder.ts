// lib/emailBuilder.ts
// Builds the candidate-placement invoice email body, subject, and
// recipient lists from a PlacementInvoice.

import {
  PlacementInvoice,
  RecipientEntry,
  RecruiterCommission,
} from './types';

// ── Hardcoded defaults ───────────────────────────────────────────────
export const DEFAULT_CC_RECIPIENTS = [
  { email: 'jason@eggersexecutivesearch.com', name: 'Jason Eggers (Owner/President)' },
  { email: 'aaron@eggersexecutivesearch.com', name: 'Aaron Rider (Managing Partner)' },
  { email: 'adrianr@eggersesearch.com',       name: 'Adrian Ridder (Approver)' },
];

// Emails that are always included as defaults — used for dedup logic
const DEFAULT_EMAILS = new Set(
  DEFAULT_CC_RECIPIENTS.map((d) => d.email.trim().toLowerCase())
);

// ── Formatting helpers ───────────────────────────────────────────────
export function formatCurrency(amount: number): string {
  if (!Number.isFinite(amount) || amount === 0) return '$0';
  const sign  = amount < 0 ? '-' : '';
  const whole = Math.round(Math.abs(amount));
  const withCommas = whole.toString().replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return `${sign}$${withCommas}`;
}

/** Format a percentage value, dropping trailing zeros (5 → "5%", 12.5 → "12.5%"). */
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

// ── Subject line ─────────────────────────────────────────────────────
export function buildSubject(inv: PlacementInvoice): string {
  const parts = [
    'EES Placement Invoice Approved',
    inv.candidateFullName || 'Candidate',
    inv.newPosition       || 'Position',
    inv.institutionName   || 'Bank',
  ];
  return parts.join(' - ');
}

// ── Recipient routing ────────────────────────────────────────────────
export function buildRecipientList(inv: PlacementInvoice): RecipientEntry[] {
  const entries: RecipientEntry[] = [];

  if (inv.apContact.email) {
    entries.push({
      email:     inv.apContact.email,
      name:      inv.apContact.name,
      role:      'to_ap',
      removable: false,
    });
  }

  for (const d of DEFAULT_CC_RECIPIENTS) {
    entries.push({ email: d.email, name: d.name, role: 'cc_default', removable: false });
  }

  for (const r of inv.recruiters) {
    if (r.email) {
      const key = r.email.trim().toLowerCase();
      // Skip if this recruiter is already a default CC recipient (Jason, Aaron, Adrian)
      // — they are already included above, no need to add a duplicate cc_recruiter entry
      if (!DEFAULT_EMAILS.has(key)) {
        entries.push({ email: r.email, name: r.name, role: 'cc_recruiter', removable: true });
      }
    }
  }

  for (const h of inv.hiringOfficials) {
    if (h.email) {
      entries.push({
        email:     h.email,
        name:      h.name + (h.position ? ` (${h.position})` : ''),
        role:      'cc_hiring',
        removable: true,
      });
    }
  }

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

  // Opening (no Dear/name)
  lines.push(
    `<p>Eggers Executive Search is pleased to submit this invoice for the successful placement of <strong>${candidate}</strong> as <strong>${position}</strong> with <strong>${bankName}</strong> in <strong>${market}</strong>.</p>`,
  );

  // Banner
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

  // Commission percentages (if any)
  if (commissions && commissions.length > 0) {
    lines.push('<p style="margin:14px 0 4px 0;"><strong>RECRUITER COMMISSION:</strong></p>');
    lines.push('<table cellpadding="3" cellspacing="0" style="border-collapse:collapse;margin-left:18px;font-family:Arial,sans-serif;font-size:13px;">');
    for (const c of commissions) {
      lines.push(`  <tr><td style="color:#666;padding-right:14px;">${esc(c.recruiterName)}:</td><td><strong>${c.commissionPercent}%</strong></td></tr>`);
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

  if (inv.contractType === 'contingent') {
    const basisText = inv.contingent.feeBasis === 'base_plus_bonus'
      ? 'Base + Year 1 Bonus'
      : 'Base Salary Only';
    lines.push(
      `  <tr><td style="color:#666;padding-right:14px;">Contract Type:</td><td>Contingent Placement Fee</td></tr>`,
      `  <tr><td style="color:#666;padding-right:14px;">Fee Basis:</td><td>${esc(basisText)}</td></tr>`,
      `  <tr><td style="color:#666;padding-right:14px;">Contract Fee %:</td><td>${inv.contingent.contractFeePercent}%</td></tr>`,
      `  <tr><td colspan="2" style="height:6px;"></td></tr>`,
      `  <tr><td style="color:#666;padding-right:14px;">Base Salary:</td><td>${formatCurrency(inv.contingent.baseSalary)}</td></tr>`,
    );
    if (inv.contingent.feeBasis === 'base_plus_bonus') {
      lines.push(
        `  <tr><td style="color:#666;padding-right:14px;">Year 1 Bonus:</td><td>${formatCurrency(inv.contingent.year1Bonus)}</td></tr>`,
      );
    }
    lines.push(
      `  <tr><td style="color:#666;padding-right:14px;"><strong>Total Compensation:</strong></td><td><strong>${formatCurrency(inv.contingent.totalCompensation)}</strong></td></tr>`,
    );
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
      lines.push(
        `  <tr><td style="color:#666;padding-right:14px;"><strong>This Invoice Represents:</strong></td><td><strong>Payment ${inv.retained.thisInvoicePayment}</strong></td></tr>`,
      );
    }
  } else {
    lines.push(
      `  <tr><td colspan="2" style="color:#9F3232;">Contract type not specified</td></tr>`,
    );
  }
  lines.push('</table>');

  // Total invoice amount banner
  const invoiceAmount = inv.contractType === 'contingent'
    ? inv.contingent.invoiceAmount
    : inv.contractType === 'retained'
      ? inv.retained.invoiceAmount
      : 0;

  lines.push(
    '<div style="border-top:3px double #1F4F8A;border-bottom:3px double #1F4F8A;padding:10px 0;margin:18px 0;text-align:center;font-family:Arial,sans-serif;">',
    `  <div style="font-size:13px;color:#555;">TOTAL INVOICE AMOUNT</div>`,
    `  <div style="font-size:22px;font-weight:bold;color:#1F4F8A;margin-top:4px;">${formatCurrency(invoiceAmount)}</div>`,
    '</div>',
  );

  // Optional notes
  if (inv.notes && inv.notes.trim()) {
    lines.push('<p style="margin:14px 0 4px 0;"><strong>NOTES:</strong></p>');
    lines.push(`<p style="margin:0 0 12px 18px;">${nl2br(inv.notes.trim())}</p>`);
  }

  // Closing — no remittance address, no "If you have any questions...", no "Thank you", no "Best regards"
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

  // No Dear/name greeting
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
    lines.push('', 'RECRUITER COMMISSION:');
    for (const c of commissions) {
      lines.push(`  ${c.recruiterName}: ${c.commissionPercent}%`);
    }
  }

  lines.push(
    '',
    'CANDIDATE INFORMATION:',
    `  Candidate Name:        ${inv.candidateFullName || '—'}`,
    '',
    `  Previous Institution:  ${inv.previousInstitution || '—'}`,
    `  Previous Position:     ${inv.previousPosition || '—'}`,
    `  Out of Building Date:  ${formatDate(inv.outOfBuildingDate) || '—'}`,
    '',
    `  New Institution:       ${inv.institutionName || '—'}`,
    `  New Position:          ${inv.newPosition || '—'}`,
    `  Location/Market:       ${inv.bankLocationMarket || '—'}`,
  );
  if (inv.specificBranchLocation) {
    lines.push(`  Branch/Office:         ${inv.specificBranchLocation}`);
  }
  lines.push(`  Official Start Date:   ${formatDate(inv.officialStartDate) || '—'}`);

  lines.push('', 'COMPENSATION & FEE BREAKDOWN:', '');
  if (inv.contractType === 'contingent') {
    const basisText = inv.contingent.feeBasis === 'base_plus_bonus'
      ? 'Base + Year 1 Bonus' : 'Base Salary Only';
    lines.push(
      `  Contract Type:         Contingent Placement Fee`,
      `  Fee Basis:             ${basisText}`,
      `  Contract Fee %:        ${inv.contingent.contractFeePercent}%`,
      '',
      `  Base Salary:           ${formatCurrency(inv.contingent.baseSalary)}`,
    );
    if (inv.contingent.feeBasis === 'base_plus_bonus') {
      lines.push(`  Year 1 Bonus:          ${formatCurrency(inv.contingent.year1Bonus)}`);
    }
    lines.push(`  Total Compensation:    ${formatCurrency(inv.contingent.totalCompensation)}`);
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

  const invoiceAmount = inv.contractType === 'contingent'
    ? inv.contingent.invoiceAmount
    : inv.contractType === 'retained'
      ? inv.retained.invoiceAmount
      : 0;

  lines.push(
    '',
    '═══════════════════════════════════════',
    `TOTAL INVOICE AMOUNT:    ${formatCurrency(invoiceAmount)}`,
    '═══════════════════════════════════════',
  );

  if (inv.notes && inv.notes.trim()) {
    lines.push('', 'NOTES:', `  ${inv.notes.trim()}`);
  }

  // No remittance address, no closing boilerplate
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