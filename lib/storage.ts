// lib/storage.ts
// Tiny localStorage wrapper for persisting uploaded placement invoices
// across page refreshes / sessions.
//
// We deliberately use localStorage (not sessionStorage) so files survive
// browser restarts. The volume is tiny — a few hundred invoices at most —
// so we just stringify the whole array on every write.
//
// Safe to call on the server: every function short-circuits when
// `window` is undefined, returning a default value.

import { PlacementInvoice } from './types';

const STORAGE_KEY = 'ees:uploaded-invoices:v2';

function hasWindow(): boolean {
  return typeof window !== 'undefined' && typeof window.localStorage !== 'undefined';
}

/**
 * Load the persisted invoice list.
 * Returns [] if storage is empty, unavailable, or contains invalid data.
 */
export function loadInvoices(): PlacementInvoice[] {
  if (!hasWindow()) return [];
  try {
    const raw = window.localStorage.getItem(STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    // Light validation — drop entries missing required fields
    return parsed.filter(
      (x): x is PlacementInvoice =>
        x && typeof x === 'object' && typeof x.id === 'string' && typeof x.fileName === 'string'
    );
  } catch (err) {
    console.warn('[storage] Could not parse persisted invoices:', err);
    return [];
  }
}

/**
 * Persist the full invoice list.
 * Silently swallows quota/serialization errors so the UI never crashes
 * — the user just won't see the file next time they open the app.
 */
export function saveInvoices(invoices: PlacementInvoice[]): void {
  if (!hasWindow()) return;
  try {
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(invoices));
  } catch (err) {
    console.warn('[storage] Could not persist invoices:', err);
  }
}

/**
 * Clear all persisted invoices.
 */
export function clearInvoices(): void {
  if (!hasWindow()) return;
  try {
    window.localStorage.removeItem(STORAGE_KEY);
  } catch {
    // ignore
  }
}
