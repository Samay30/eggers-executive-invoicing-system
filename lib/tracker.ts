// lib/tracker.ts
// Builds the row of values appended to the Master Placements and Invoice Tracker
// when Adrian approves an invoice.
//
// === IMPORTANT: ADJUST THIS MAPPING TO MATCH YOUR ACTUAL TRACKER ===
//
// The order of entries in TRACKER_COLUMNS is the LEFT-TO-RIGHT order
// the row will be written in. Edit this list so it matches the column
// order of your Master Placements and Invoice Tracker.xlsx.
//
// If your tracker uses a formatted Excel TABLE (not just a sheet), set
// TRACKER_TABLE in your env vars to the table's name — then the columns
// will be matched by NAME not by position, and the order below doesn't
// have to be exact.

import { PlacementInvoice, RecruiterCommission } from './types';
import { formatCurrency, formatDate, formatPercent } from './emailBuilder';

/**
 * One entry per tracker column, in the order they appear in the sheet.
 * The `value` function receives the approved invoice plus the optional
 * commissions array, and returns the cell value (string, number, or null).
 */
export interface TrackerColumn {
  header: string;
  value:  (inv: PlacementInvoice, commissions: RecruiterCommission[]) => string | number | null;
}

/** Helper: look up a recruiter's commission percent from the parallel array. */
function commissionFor(name: string, commissions: RecruiterCommission[]): number | '' {
  if (!name) return '';
  const found = commissions.find(
    (c) => c.recruiterName.trim().toLowerCase() === name.trim().toLowerCase()
  );
  return found ? found.commissionPercent : '';
}

export const TRACKER_COLUMNS: TrackerColumn[] = [
  { header: 'Approved Date',         value: (inv) => inv.approvedAt ? formatDate(inv.approvedAt.split('T')[0]) : formatDate(new Date().toISOString().split('T')[0]) },
  { header: 'Candidate Name',        value: (inv) => inv.candidateFullName || '' },
  { header: 'Previous Institution',  value: (inv) => inv.previousInstitution || '' },
  { header: 'Previous Position',     value: (inv) => inv.previousPosition || '' },
  { header: 'New Institution (Bank)',value: (inv) => inv.institutionName || '' },
  { header: 'New Position',          value: (inv) => inv.newPosition || '' },
  { header: 'Location / Market',     value: (inv) => inv.bankLocationMarket || '' },
  { header: 'Branch / Office',       value: (inv) => inv.specificBranchLocation || '' },
  { header: 'Out of Building Date',  value: (inv) => formatDate(inv.outOfBuildingDate) },
  { header: 'Official Start Date',   value: (inv) => formatDate(inv.officialStartDate) },
  { header: 'Recruiter 1',           value: (inv) => inv.recruiters[0]?.name || '' },
  { header: 'Recruiter 1 Commission %', value: (inv, comms) => commissionFor(inv.recruiters[0]?.name || '', comms) },
  { header: 'Recruiter 2',           value: (inv) => inv.recruiters[1]?.name || '' },
  { header: 'Recruiter 2 Commission %', value: (inv, comms) => commissionFor(inv.recruiters[1]?.name || '', comms) },
  { header: 'Recruiter 3',           value: (inv) => inv.recruiters[2]?.name || '' },
  { header: 'Recruiter 3 Commission %', value: (inv, comms) => commissionFor(inv.recruiters[2]?.name || '', comms) },
  { header: 'Contract Type',         value: (inv) => inv.contractType === 'contingent' ? 'Contingent' : inv.contractType === 'retained' ? 'Retained' : '' },
  { header: 'Fee Basis',             value: (inv) => {
    if (inv.contractType !== 'contingent') return '';
    if (inv.contingent.feeBasis === 'base_plus_bonus') return 'Base + Year 1 Bonus';
    if (inv.contingent.feeBasis === 'base_only')       return 'Base Salary Only';
    return '';
  } },
  { header: 'Contract Fee %',        value: (inv) => inv.contractType === 'contingent' ? formatPercent(inv.contingent.contractFeePercent) : '' },
  { header: 'Base Salary',           value: (inv) => inv.contractType === 'contingent' ? inv.contingent.baseSalary : '' },
  { header: 'Year 1 Bonus',          value: (inv) => inv.contractType === 'contingent' && inv.contingent.feeBasis === 'base_plus_bonus' ? inv.contingent.year1Bonus : '' },
  { header: 'Total Compensation',    value: (inv) => inv.contractType === 'contingent' ? inv.contingent.totalCompensation : '' },
  { header: 'Total Retained Fee',    value: (inv) => inv.contractType === 'retained' ? inv.retained.totalRetainedFee : '' },
  { header: 'This Payment #',        value: (inv) => inv.contractType === 'retained' && inv.retained.thisInvoicePayment ? `Payment ${inv.retained.thisInvoicePayment}` : '' },
  { header: 'Invoice Amount',        value: (inv) => {
    if (inv.contractType === 'contingent') return inv.contingent.invoiceAmount;
    if (inv.contractType === 'retained')   return inv.retained.invoiceAmount;
    return '';
  } },
  { header: 'AP Contact Name',       value: (inv) => inv.apContact.name || '' },
  { header: 'AP Contact Email',      value: (inv) => inv.apContact.email || '' },
  { header: 'Approved By',           value: (inv) => inv.approvedBy || '' },
  { header: 'Source File',           value: (inv) => inv.fileName || '' },
  { header: 'Notes',                 value: (inv) => inv.notes || '' },
];

/**
 * Build the array of cell values to write, in column order.
 * Returns currency amounts as raw numbers so Excel formats them correctly,
 * not as pre-formatted strings. Empty strings become null for proper
 * "blank cell" semantics.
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
 * Human-readable summary of what would be written, useful for logging
 * and for showing the user a confirmation of what got appended.
 */
export function summariseTrackerRow(invoice: PlacementInvoice): string {
  const candidate = invoice.candidateFullName || '(no candidate name)';
  const bank      = invoice.institutionName    || '(no bank)';
  const amount    = invoice.contractType === 'contingent'
    ? invoice.contingent.invoiceAmount
    : invoice.contractType === 'retained'
      ? invoice.retained.invoiceAmount
      : 0;
  return `${candidate} → ${bank} (${formatCurrency(amount)})`;
}
