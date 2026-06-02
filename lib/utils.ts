// lib/utils.ts

/**
 * Format a date value from Excel into a readable string.
 * Handles JS Date objects, serial numbers, and string dates.
 */
export function formatDate(value: unknown): string {
  if (!value) return '';
  const d = new Date(value as string);
  if (!isNaN(d.getTime())) {
    return d.toLocaleDateString('en-GB', {
      day: 'numeric',
      month: 'short',
      year: 'numeric',
    });
  }
  return String(value).trim();
}

/**
 * Format a numeric value as USD currency.
 * e.g. 155000 => "$155,000"
 */
export function formatMoney(value: unknown): string {
  if (!value && value !== 0) return '';
  const raw = String(value).replace(/[^0-9.]/g, '');
  const n = parseFloat(raw);
  if (isNaN(n)) return String(value).trim();
  return '$' + n.toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: 0 });
}

/**
 * Format a decimal or integer as a percentage.
 * e.g. 0.28 => "28%", 28 => "28%"
 */
export function formatPct(value: unknown): string {
  if (!value) return '';
  let n = parseFloat(String(value));
  if (isNaN(n)) return String(value).trim();
  if (n > 0 && n < 1) n = n * 100;
  return n.toFixed(0) + '%';
}

/**
 * Generate a short unique ID for locally-created records.
 */
export function generateId(): string {
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
}

/**
 * Check whether a string looks like an email address.
 */
export function isEmail(value: string): boolean {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value.trim());
}

/**
 * Truncate a string and add ellipsis if it exceeds maxLength.
 */
export function truncate(str: string, maxLength: number): string {
  if (str.length <= maxLength) return str;
  return str.slice(0, maxLength - 1) + '…';
}

/**
 * Escape HTML special characters to prevent XSS in dangerouslySetInnerHTML.
 */
export function escapeHtml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}
