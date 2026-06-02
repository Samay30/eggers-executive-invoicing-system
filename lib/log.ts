// lib/log.ts
// Types and pure helpers for the approval log.
// The log is a JSON array stored in OneDrive (see lib/graph.ts).
// Reading and writing happens via /api/log; this file just defines
// the shape of an entry and a few utilities.

import { PlacementInvoice } from './types';

/**
 * One row in the approval log.
 * Append-only — we never mutate existing entries.
 */
export interface LogEntry {
  // Stable identifier used to dedupe across re-approvals.
  // For OneDrive files this is `od-${fileId}`; for manual uploads it's
  // the locally-generated ID. Matches PlacementInvoice.id.
  id: string;

  // OneDrive item ID (only set for OneDrive-sourced approvals).
  // Used to map log entries back to current OneDrive listings.
  fileId?: string;

  fileName:        string;
  candidateName:   string;
  institutionName: string;
  totalBill:       string;

  // ISO timestamp of approval
  approvedAt: string;

  // List of email addresses the approval was sent to
  sentTo: string[];

  // Free-text source marker so we can tell uploads apart from OneDrive picks
  source: 'onedrive' | 'upload';
}

/**
 * Loose runtime guard so a corrupted/older log file doesn't crash the app.
 * Returns true for entries that have at least the fields we depend on.
 */
export function isLogEntry(x: unknown): x is LogEntry {
  if (!x || typeof x !== 'object') return false;
  const e = x as Record<string, unknown>;
  return (
    typeof e.id === 'string' &&
    typeof e.fileName === 'string' &&
    typeof e.approvedAt === 'string' &&
    Array.isArray(e.sentTo)
  );
}

/**
 * Filter raw JSON-parsed array down to valid LogEntry instances.
 */
export function sanitizeLogEntries(raw: unknown): LogEntry[] {
  if (!Array.isArray(raw)) return [];
  return raw.filter(isLogEntry);
}

/**
 * Build a LogEntry from the invoice + send info captured at approval time.
 * Adapts to the v2 PlacementInvoice shape (contingent vs retained).
 */
export function buildLogEntry(
  invoice: PlacementInvoice,
  sentTo: string[],
  source: LogEntry['source']
): LogEntry {
  const amount =
    invoice.contractType === 'contingent'
      ? invoice.contingent.invoiceAmount
      : invoice.contractType === 'retained'
        ? invoice.retained.invoiceAmount
        : 0;

  return {
    id:              invoice.id,
    fileId:          invoice.fileId,
    fileName:        invoice.fileName,
    candidateName:   invoice.candidateFullName,
    institutionName: invoice.institutionName,
    totalBill:       amount > 0 ? `$${Math.round(amount).toLocaleString()}` : '',
    approvedAt:      new Date().toISOString(),
    sentTo,
    source,
  };
}

/**
 * Index the log by OneDrive fileId for O(1) lookups when rendering
 * the OneDrive sidebar. Latest approval wins if a file is approved
 * more than once.
 */
export function indexByFileId(entries: LogEntry[]): Map<string, LogEntry> {
  const map = new Map<string, LogEntry>();
  for (const entry of entries) {
    if (!entry.fileId) continue;
    const existing = map.get(entry.fileId);
    if (!existing || entry.approvedAt > existing.approvedAt) {
      map.set(entry.fileId, entry);
    }
  }
  return map;
}
