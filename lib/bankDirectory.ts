// lib/bankDirectory.ts
// Keeps Bank HQ / AP-billing / hiring-official contact info per institution
// across placements. Two problems this solves:
//
//   1. The second (and later) invoice for a bank we've already placed at
//      shouldn't require re-typing HQ address, AP contact, and hiring
//      officials from scratch in the "Client Invoice Information" section —
//      this gives the UI a lookup to offer an autofill from.
//   2. When that contact info DOES change (new AP contact, HR turnover,
//      etc.), the prior version isn't simply lost — it's kept in `history`
//      so anyone can see "who we used to deal with here."
//
// This tracks the SAME shape as ClientInvoiceInfo (bankHeadquarters,
// apBillingContact, hiringContacts) — the manually-entered section that
// actually drives the sent email — not the legacy extracted
// headquarters/apContact/hiringOfficials fields, which aren't rendered
// or used anywhere in the current UI/email.
//
// Storage: a single JSON file in OneDrive (bank_directory.json), read/write
// via lib/graph.ts, same pattern as the Loxo drafts and approval log.

import { readBankDirectory, writeBankDirectory } from './graph';
import {
  BankRecord,
  BankRecordSnapshot,
  PlacementInvoice,
  ClientInvoiceContact,
} from './types';

// Cap history length per bank so the file can't grow without bound.
const MAX_HISTORY_PER_BANK = 25;

/** Normalize an institution name into a stable lookup key. */
export function normalizeInstitutionKey(name: string): string {
  return (name || '').trim().toLowerCase().replace(/\s+/g, ' ');
}

/** Type-guard + shallow validation for records coming out of the JSON file. */
function isBankRecord(v: unknown): v is BankRecord {
  if (!v || typeof v !== 'object') return false;
  const r = v as Record<string, unknown>;
  return typeof r.institutionKey === 'string' && typeof r.current === 'object';
}

async function loadDirectory(): Promise<BankRecord[]> {
  const raw = await readBankDirectory();
  return raw.filter(isBankRecord);
}

/**
 * Look up the stored contact info for an institution by name (case/whitespace
 * insensitive exact match on the normalized key). Returns null if we've never
 * seen this bank before.
 */
export async function findBankRecord(institutionName: string): Promise<BankRecord | null> {
  const key = normalizeInstitutionKey(institutionName);
  if (!key) return null;
  const directory = await loadDirectory();
  return directory.find((r) => r.institutionKey === key) || null;
}

/** List every bank we have on file, sorted alphabetically — for an autocomplete/dropdown. */
export async function listBankRecords(): Promise<BankRecord[]> {
  const directory = await loadDirectory();
  return [...directory].sort((a, b) => a.institutionName.localeCompare(b.institutionName));
}

function contactHasData(c?: ClientInvoiceContact): boolean {
  return !!c && (!!c.name || !!c.email || !!c.phone);
}

function isBlankSnapshotData(
  bankHeadquarters: BankRecordSnapshot['bankHeadquarters'],
  apBillingContact: BankRecordSnapshot['apBillingContact'],
  hiringContacts: ClientInvoiceContact[],
): boolean {
  const hqBlank = !bankHeadquarters.bankName && !bankHeadquarters.address;
  const apBlank = !apBillingContact.name && !apBillingContact.address &&
    !apBillingContact.phone && !apBillingContact.email;
  const hireBlank = hiringContacts.length === 0 || !hiringContacts.some(contactHasData);
  return hqBlank && apBlank && hireBlank;
}

// Deep-equality check limited to the fields we actually track, so unrelated
// invoice edits (compensation, dates, etc.) never trigger a spurious history
// entry — only an actual change to HQ/AP/hiring-official info does.
function snapshotsEqual(a: BankRecordSnapshot, b: BankRecordSnapshot): boolean {
  const norm = (s: BankRecordSnapshot) => JSON.stringify({
    bankHeadquarters: s.bankHeadquarters,
    apBillingContact: s.apBillingContact,
    hiringContacts:   s.hiringContacts,
  });
  return norm(a) === norm(b);
}

/**
 * Record (or update) a bank's contact info from an approved invoice's
 * "Client Invoice Information" section.
 *
 * - New institution → creates a fresh record with empty history.
 * - Existing institution, info unchanged → no-op (avoids cluttering history
 *   with duplicate snapshots every time the same bank is placed at again).
 * - Existing institution, info changed → the OLD "current" snapshot is
 *   pushed onto `history` (newest first, capped at MAX_HISTORY_PER_BANK)
 *   before being replaced, so nothing is lost.
 * - If the invoice's Client Invoice Information section was left blank
 *   entirely (common for repeat clients where the submitter didn't fill it
 *   in because they already have contacts on file elsewhere), this is a
 *   no-op rather than overwriting good data with blanks.
 *
 * Best-effort: callers should treat failures here as non-fatal to whatever
 * larger operation (e.g. tracker append) triggered this.
 */
export async function upsertBankRecordFromInvoice(
  invoice: PlacementInvoice
): Promise<{ status: 'created' | 'updated' | 'unchanged' | 'skipped'; institutionKey: string }> {
  const institutionName = (invoice.institutionName || '').trim();
  const key = normalizeInstitutionKey(institutionName);
  if (!key) return { status: 'skipped', institutionKey: '' };

  const cii = invoice.clientInvoiceInfo;
  if (!cii) return { status: 'skipped', institutionKey: key };

  const bankHeadquarters = cii.bankHeadquarters || { bankName: '', address: '' };
  const apBillingContact = cii.apBillingContact || { name: '', address: '', phone: '', email: '' };
  const hiringContacts   = cii.hiringContacts   || [];

  // Don't let a blank/incomplete submission wipe out good info already on file.
  if (isBlankSnapshotData(bankHeadquarters, apBillingContact, hiringContacts)) {
    return { status: 'skipped', institutionKey: key };
  }

  const nextSnapshot: BankRecordSnapshot = {
    bankHeadquarters,
    apBillingContact,
    hiringContacts,
    recordedAt:    new Date().toISOString(),
    fromInvoiceId: invoice.id || '',
    fromCandidate: invoice.candidateFullName || '',
  };

  const directory = await loadDirectory();
  const idx = directory.findIndex((r) => r.institutionKey === key);

  if (idx === -1) {
    directory.push({
      institutionName,
      institutionKey: key,
      current: nextSnapshot,
      history: [],
    });
    await writeBankDirectory(directory);
    return { status: 'created', institutionKey: key };
  }

  const existing = directory[idx];
  if (snapshotsEqual(existing.current, nextSnapshot)) {
    // Still refresh the display name / last-seen invoice pointer even when
    // the contact info itself hasn't changed.
    if (existing.institutionName !== institutionName) {
      directory[idx] = { ...existing, institutionName };
      await writeBankDirectory(directory);
    }
    return { status: 'unchanged', institutionKey: key };
  }

  const history = [existing.current, ...existing.history].slice(0, MAX_HISTORY_PER_BANK);
  directory[idx] = {
    institutionName,
    institutionKey: key,
    current: nextSnapshot,
    history,
  };
  await writeBankDirectory(directory);
  return { status: 'updated', institutionKey: key };
}
