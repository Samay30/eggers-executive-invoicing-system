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
import { formatCurrency, formatDate, getContingentBreakdown, getInvoiceAmount } from './emailBuilder';

export interface TrackerColumn {
  header: string;
  value:  (inv: PlacementInvoice, commissions: RecruiterCommission[]) => string | number | null;
}

/**
 * Raw "City, State" (or "City, State ZIP") string for the placement.
 * Prefers the bank/job market location; falls back to the branch/office
 * location when the market field wasn't populated.
 */
function locationString(inv: PlacementInvoice): string {
  return (inv.bankLocationMarket || inv.specificBranchLocation || '').trim();
}

/** City portion of "City, State[ ZIP]" (everything before the last comma). */
function cityOf(inv: PlacementInvoice): string {
  const loc = locationString(inv);
  if (!loc) return '';
  const i = loc.lastIndexOf(',');
  return (i === -1 ? loc : loc.slice(0, i)).trim();
}

/**
 * State portion of "City, State[ ZIP]" (everything after the last comma,
 * with any trailing ZIP/ZIP+4 stripped off). Falls back to the branch/office
 * location — same source cityOf() uses — so the two stay consistent instead
 * of city showing up while state silently comes back blank.
 */
function stateOf(inv: PlacementInvoice): string {
  const loc = locationString(inv);
  if (!loc) return '';
  const i = loc.lastIndexOf(',');
  if (i === -1) return '';
  return loc
    .slice(i + 1)
    .trim()
    .replace(/\s*\d{5}(-\d{4})?\s*$/, '') // drop a trailing ZIP or ZIP+4
    .trim();
}

/** Trimmed, non-empty recruiter names in order (recruiter 1, 2, 3…). */
function recruiterList(inv: PlacementInvoice): string[] {
  return (inv.recruiters || [])
    .map((r) => (r?.name || '').trim())
    .filter(Boolean);
}

/** Candidate Recruiter = the first (primary) recruiter on the placement. */
function candidateRecruiter(inv: PlacementInvoice): string {
  return recruiterList(inv)[0] || '';
}

/**
 * Client Recruiter = the SECOND recruiter on the placement. If it's a
 * three-way split, recruiters 2+ are joined so none are dropped.
 */
function clientRecruiter(inv: PlacementInvoice): string {
  return recruiterList(inv).slice(1).join(' / ');
}

/**
 * Invoice amount for whichever contract type applies. Uses the same live
 * derivation as the rest of the app (getInvoiceAmount), NOT the stored
 * contingent.invoiceAmount / retained.invoiceAmount fields — those are only
 * populated once at form extraction time and go stale the moment someone
 * edits compensation fields afterward (e.g. switching Fee Basis to
 * "Base + Bonus", changing base salary, bonus, or fee %). Deriving live here
 * keeps the tracker in sync with what's actually shown/sent for the invoice.
 */
function invoiceAmount(inv: PlacementInvoice): number | '' {
  if (inv.contractType !== 'contingent' && inv.contractType !== 'retained') return '';
  return getInvoiceAmount(inv);
}

export const TRACKER_COLUMNS: TrackerColumn[] = [
  // A - calculated column in the table; send null so Excel auto-fills =YEAR(Start Date)
  { header: 'Year', value: () => null },
  // B - date the placement form was processed/approved
  { header: 'Placement Form',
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
  // G - newly created rows haven't actually gone out yet; the invoice send
  // flow / resend flow is what flips this to "Sent and Pending" or
  // "Received" later. PRESERVE_ON_UPDATE (lib/graph.ts) already protects
  // this column from being clobbered on resend, so it's safe to seed it
  // with the accurate starting state here.
  { header: 'Pending/Received', value: () => 'Not Sent' },
  // H
  { header: 'Invoice Amount', value: (inv) => invoiceAmount(inv) },
  // I
  { header: 'Position Title', value: (inv) => inv.newPosition || '' },
  // J - candidate-side recruiter = the primary (first) recruiter
  { header: 'Candidate Recruiter', value: (inv) => candidateRecruiter(inv) },
  // K - client-side recruiter = the second recruiter on the split
  { header: 'Client Recruiter', value: (inv) => clientRecruiter(inv) },
  // L - commission not paid out at placement time
  { header: 'Recruiter Payment', value: () => 'Not Paid' },
  // M
  { header: 'Base', value: (inv) => inv.contractType === 'contingent' ? inv.contingent.baseSalary : '' },
  // N
  { header: 'Bonus',
    value: (inv) => inv.contractType === 'contingent' && inv.contingent.feeBasis === 'base_plus_bonus'
      ? inv.contingent.year1Bonus : '' },
  // O
  // O - derived live (base [+ bonus]), not the stale extraction-time field,
  // so a later fee-basis / base / bonus edit shows up here too.
  { header: 'Total Billable Comp',
    value: (inv) => inv.contractType === 'contingent' ? getContingentBreakdown(inv).totalCompensation : '' },
  // P - stored as a fraction (0.25) to match the column's percent format
  { header: 'Fee %',
    value: (inv) => inv.contractType === 'contingent'
      ? Math.round((inv.contingent.contractFeePercent / 100) * 10000) / 10000 : '' },
  // Q - no third-party fee field on the form; left blank
  { header: 'Additional 3rd Party Fee %', value: () => '' },
  // R - city portion of the market/location
  { header: 'City', value: (inv) => cityOf(inv) },
  // S - state portion of the market/location
  { header: 'State', value: (inv) => stateOf(inv) },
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
  const amount    = invoiceAmount(invoice) || 0;
  return `${candidate} -> ${bank} (${formatCurrency(amount)})`;
}