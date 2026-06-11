// lib/tracker.ts
// Builds the row of values appended to the Master Placements and Invoice Tracker
// when an invoice is approved.
//
// This mapping matches the LIVE file: sheet "Master Invoice Tracker",
// formatted Excel table "Table1", 18 columns (A:R) in this exact order:
//
//   A  Year
//   B  Candidate Placement Form Received
//   C  Invoice Sent Date
//   D  Start Date
//   E  Candidate Name
//   F  Bank Info
//   G  Pending/Received
//   H  Invoice Amount
//   I  Position Title
//   J  Candidate Recruiter
//   K  Client Recruiter
//   L  Recruiter Payment
//   M  Base
//   N  Bonus
//   O  Total Billable Comp
//   P  Fee %
//   Q  Additional 3rd Party Fee %
//   R  Location
//
// IMPORTANT: the Microsoft Graph table rows/add API appends values by
// POSITION, left to right. The order of TRACKER_COLUMNS below must stay
// identical to the column order in the workbook, or values land in the
// wrong cells. Set TRACKER_TABLE=Table1 so writes go through the Tables
// API (auto-extends formatting and stays anchored to the table).

import { PlacementInvoice, RecruiterCommission } from './types';
import { formatCurrency, formatDate } from './emailBuilder';

export interface TrackerColumn {
  header: string;
  value:  (inv: PlacementInvoice, commissions: RecruiterCommission[]) => string | number | null;
}

/** Year (number) derived from the official start date; falls back to current year. */
function startYear(inv: PlacementInvoice): number {
  const m = (inv.officialStartDate || '').match(/^(\d{4})-\d{2}-\d{2}$/);
  if (m) return parseInt(m[1], 10);
  return new Date().getFullYear();
}

/** Names of all recruiters on the placement, joined for the single cell. */
function recruiterNames(inv: PlacementInvoice): string {
  return (inv.recruiters || [])
    .map((r) => (r?.name || '').trim())
    .filter(Boolean)
    .join(' / ');
}

/** Invoice amount for whichever contract type applies. */
function invoiceAmount(inv: PlacementInvoice): number | '' {
  if (inv.contractType === 'contingent') return inv.contingent.invoiceAmount;
  if (inv.contractType === 'retained')   return inv.retained.invoiceAmount;
  return '';
}

export const TRACKER_COLUMNS: TrackerColumn[] = [
  // A
  { header: 'Year', value: (inv) => startYear(inv) },
  // B - date the placement form was processed/approved
  { header: 'Candidate Placement Form Received',
    value: (inv) => formatDate((inv.approvedAt || inv.uploadedAt || new Date().toISOString()).split('T')[0]) },
  // C - invoice goes out on approval, so use the approval date
  { header: 'Invoice Sent Date',
    value: (inv) => formatDate((inv.approvedAt || new Date().toISOString()).split('T')[0]) },
  // D
  { header: 'Start Date', value: (inv) => formatDate(inv.officialStartDate) },
  // E
  { header: 'Candidate Name', value: (inv) => inv.candidateFullName || '' },
  // F
  { header: 'Bank Info', value: (inv) => inv.institutionName || '' },
  // G - freshly approved invoices are sent and awaiting payment
  { header: 'Pending/Received', value: () => 'Sent and Pending' },
  // H
  { header: 'Invoice Amount', value: (inv) => invoiceAmount(inv) },
  // I
  { header: 'Position Title', value: (inv) => inv.newPosition || '' },
  // J
  { header: 'Candidate Recruiter', value: (inv) => recruiterNames(inv) },
  // K - no client-recruiter field on the form; left blank
  { header: 'Client Recruiter', value: () => '' },
  // L - commission not paid out at placement time
  { header: 'Recruiter Payment', value: () => 'Not Paid' },
  // M
  { header: 'Base', value: (inv) => inv.contractType === 'contingent' ? inv.contingent.baseSalary : '' },
  // N
  { header: 'Bonus',
    value: (inv) => inv.contractType === 'contingent' && inv.contingent.feeBasis === 'base_plus_bonus'
      ? inv.contingent.year1Bonus : '' },
  // O
  { header: 'Total Billable Comp',
    value: (inv) => inv.contractType === 'contingent' ? inv.contingent.totalCompensation : '' },
  // P - stored as a fraction (0.25) to match the column's percent format
  { header: 'Fee %',
    value: (inv) => inv.contractType === 'contingent'
      ? Math.round((inv.contingent.contractFeePercent / 100) * 10000) / 10000 : '' },
  // Q - no third-party fee field on the form; left blank
  { header: 'Additional 3rd Party Fee %', value: () => '' },
  // R
  { header: 'Location', value: (inv) => inv.bankLocationMarket || inv.specificBranchLocation || '' },
];

/**
 * Build the array of cell values to write, in column order (A..R).
 * Currency/comp amounts stay raw numbers so Excel formats them. Empty
 * strings become null for proper blank-cell semantics.
 */
export function buildTrackerRow(
  invoice: PlacementInvoice,
  commissions: RecruiterCommission[] = []
): (string | number | null)[] {
  return TRACKER_COLUMNS.map((col) => {
    const v = col.value(invoice, commissions);
    if (v === '' || v === undefined) return null;
    return v;
  });
}

/**
 * Build a header -> value record (keys are the tracker column headers).
 * Passed to appendTrackerRow so the row can be aligned to the live table's
 * actual columns by name, which removes any dependence on column count or
 * order matching between this code and the file.
 */
export function buildTrackerRecord(
  invoice: PlacementInvoice,
  commissions: RecruiterCommission[] = []
): Record<string, string | number | null> {
  const out: Record<string, string | number | null> = {};
  for (const col of TRACKER_COLUMNS) {
    const v = col.value(invoice, commissions);
    out[col.header] = v === '' || v === undefined ? null : v;
  }
  return out;
}

/** Human-readable summary of what was written, for logging and confirmation. */
export function summariseTrackerRow(invoice: PlacementInvoice): string {
  const candidate = invoice.candidateFullName || '(no candidate name)';
  const bank      = invoice.institutionName    || '(no bank)';
  const amount    = invoice.contractType === 'contingent'
    ? invoice.contingent.invoiceAmount
    : invoice.contractType === 'retained'
      ? invoice.retained.invoiceAmount
      : 0;
  return `${candidate} -> ${bank} (${formatCurrency(amount)})`;
}