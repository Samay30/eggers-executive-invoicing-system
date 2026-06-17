// lib/graph.ts
// Microsoft Graph API client for OneDrive / SharePoint integration.
// Pulls invoice workbooks from:
//   Eggers Executive Search > Documents > EES Placements
//     > New Placement Form Process > 2026 Placements
// and appends approved rows to the Master Placements and Invoice Tracker.

const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';

// ── Token management ──────────────────────────────────────────────────

interface TokenResponse {
  access_token: string;
  expires_in:   number;
  token_type:   string;
}

let cachedToken: string | null = null;
let tokenExpiry: number        = 0;

export async function getAccessToken(): Promise<string> {
  if (cachedToken && Date.now() < tokenExpiry) return cachedToken;

  const tenantId     = process.env.AZURE_TENANT_ID;
  const clientId     = process.env.AZURE_CLIENT_ID;
  const clientSecret = process.env.AZURE_CLIENT_SECRET;

  if (!tenantId || !clientId || !clientSecret) {
    throw new Error('Azure AD credentials are not configured.');
  }

  const res = await fetch(
    `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`,
    {
      method:  'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body:    new URLSearchParams({
        grant_type:    'client_credentials',
        client_id:     clientId,
        client_secret: clientSecret,
        scope:         'https://graph.microsoft.com/.default',
      }),
    }
  );

  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Token request failed: ${err}`);
  }

  const data: TokenResponse = await res.json();
  cachedToken = data.access_token;
  tokenExpiry = Date.now() + (data.expires_in - 60) * 1000;
  return cachedToken;
}

// ── OneDrive file listing ─────────────────────────────────────────────

export interface OneDriveFile {
  id:                   string;
  name:                 string;
  size:                 number;
  createdDateTime:      string;
  lastModifiedDateTime: string;
  webUrl:               string;
  /** Which submitter subfolder this file came from (e.g. "Aaron Rider"). */
  submitterFolder?:     string;
}

/**
 * Get the base "drive" Graph endpoint for the configured location.
 * Resolution order:
 *   1. ONEDRIVE_DRIVE_ID — point at any specific drive (works for both
 *      personal OneDrive and SharePoint document libraries)
 *   2. ONEDRIVE_SITE_ID — point at a SharePoint site's default drive
 *   3. fall back to /me/drive (the app-registration user's OneDrive)
 */
function buildDriveBaseEndpoint(): string {
  const driveId = process.env.ONEDRIVE_DRIVE_ID;
  const siteId  = process.env.ONEDRIVE_SITE_ID;
  if (driveId) return `${GRAPH_BASE}/drives/${driveId}`;
  if (siteId)  return `${GRAPH_BASE}/sites/${siteId}/drive`;
  return `${GRAPH_BASE}/me/drive`;
}

/**
 * Folder we pull invoices from. On the SharePoint site this is now:
 *   Shared Documents / EES Placements / New Placement Form Process / 2026 Placements
 * The path is appended after `:/` to the drive base.
 *
 * The 2026 Placements folder may contain the invoice .xlsx files directly,
 * OR a set of per-submitter subfolders that each hold the .xlsx files —
 * listInvoiceFiles() handles both layouts.
 *
 * Override with ONEDRIVE_PLACEMENTS_PATH env var (e.g. point at the 2027
 * folder next year) or pin the exact folder with ONEDRIVE_PLACEMENTS_FOLDER_ID.
 */
function getPlacementsBasePath(): string {
  return (
    process.env.ONEDRIVE_PLACEMENTS_PATH ||
    'EES Placements/New Placement Form Process/2026 Placements'
  );
}

interface GraphItem {
  id:                   string;
  name:                 string;
  size?:                number;
  createdDateTime?:     string;
  lastModifiedDateTime?: string;
  webUrl?:              string;
  file?:                object;
  folder?:              object;
}

async function graphGet(endpoint: string): Promise<GraphItem[]> {
  const token = await getAccessToken();
  const res   = await fetch(endpoint, { headers: { Authorization: `Bearer ${token}` } });
  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Graph GET ${endpoint} failed: ${res.status} ${err}`);
  }
  const data = await res.json();
  return Array.isArray(data.value) ? data.value : [];
}

const XLSX_SELECT = 'id,name,size,createdDateTime,lastModifiedDateTime,webUrl,file,folder';

/** Pull every .xlsx/.xls file out of a Graph children listing. */
function collectXlsx(
  items: GraphItem[],
  submitterFolder: string | undefined,
  out: OneDriveFile[],
): void {
  for (const it of items) {
    if (!it.file) continue;
    const nameLower = it.name.toLowerCase();
    if (!nameLower.endsWith('.xlsx') && !nameLower.endsWith('.xls')) continue;
    out.push({
      id:                   it.id,
      name:                 it.name,
      size:                 it.size || 0,
      createdDateTime:      it.createdDateTime || '',
      lastModifiedDateTime: it.lastModifiedDateTime || '',
      webUrl:               it.webUrl || '',
      submitterFolder,
    });
  }
}

/**
 * Lists every Excel invoice file inside the 2026 Placements folder.
 *
 * The folder layout can be either of:
 *   {2026 Placements}/*.xlsx                         (files sit directly here)
 *   {2026 Placements}/{submitter}/*.xlsx             (per-submitter subfolders)
 * Both are handled: files found at the top level are included as-is, and each
 * subfolder is walked one level deep with its files tagged by folder name.
 *
 * Returns a flat list. Resolution: ONEDRIVE_PLACEMENTS_FOLDER_ID (point it at
 * the 2026 Placements folder) is tried first; otherwise we walk by path.
 */
export async function listInvoiceFiles(): Promise<OneDriveFile[]> {
  const driveBase = buildDriveBaseEndpoint();
  const folderId  = process.env.ONEDRIVE_PLACEMENTS_FOLDER_ID;

  // Step 1: list the contents of the 2026 Placements folder.
  const rootEndpoint = folderId
    ? `${driveBase}/items/${folderId}/children?$select=${XLSX_SELECT}`
    : `${driveBase}/root:/${encodeURI(getPlacementsBasePath())}:/children?$select=${XLSX_SELECT}`;

  let topLevel: GraphItem[];
  try {
    topLevel = await graphGet(rootEndpoint);
  } catch (err) {
    // Surface the underlying error message so the UI shows something useful
    throw new Error(`Could not open the 2026 Placements folder. ${err instanceof Error ? err.message : err}`);
  }

  const results: OneDriveFile[] = [];

  // Step 2a: any .xlsx files sitting directly in 2026 Placements.
  collectXlsx(topLevel, undefined, results);

  // Step 2b: walk one level into each subfolder (per-submitter layout).
  const subfolders = topLevel.filter((i) => i.folder !== undefined);
  for (const folder of subfolders) {
    const childrenEndpoint = `${driveBase}/items/${folder.id}/children?$select=${XLSX_SELECT}`;
    try {
      const items = await graphGet(childrenEndpoint);
      collectXlsx(items, folder.name, results);
    } catch (err) {
      console.warn(`[listInvoiceFiles] could not list folder "${folder.name}":`, err);
    }
  }

  // Sort newest first
  results.sort((a, b) => (b.lastModifiedDateTime || '').localeCompare(a.lastModifiedDateTime || ''));
  return results;
}

/**
 * Download the raw binary content of a file by its OneDrive item ID.
 * Returns an ArrayBuffer suitable for passing to XLSX.read().
 */
export async function downloadFile(fileId: string): Promise<ArrayBuffer> {
  const token    = await getAccessToken();
  const endpoint = `${buildDriveBaseEndpoint()}/items/${fileId}/content`;

  const res = await fetch(endpoint, {
    headers: { Authorization: `Bearer ${token}` },
  });

  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Failed to download file ${fileId}: ${err}`);
  }

  return res.arrayBuffer();
}

// ── Approval log (JSON file in OneDrive) ─────────────────────────────
// The approval log lives at:
//   EES Placements / _log / invoice_log.json
// We keep it in a sibling folder so it doesn't clutter the main placement
// listing. The file is created on first write via the PUT-by-path API,
// which auto-creates intermediate folders.

const LOG_FOLDER_NAME = '_log';
const LOG_FILE_NAME   = 'invoice_log.json';

/**
 * Build the Graph endpoint for the log file, using whichever drive
 * configuration is available (drive ID, site ID, or default /me/drive).
 *
 * Returns endpoints WITHOUT the trailing :/content — caller appends
 * :/content for reads, or the path itself is used for uploads.
 */
function buildLogPathEndpoint(): string {
  // Log file sits next to the placement folder on the same SharePoint drive
  const path = `EES Placements/${LOG_FOLDER_NAME}/${LOG_FILE_NAME}`;
  return `${buildDriveBaseEndpoint()}/root:/${encodeURI(path)}`;
}

/**
 * Read the raw JSON contents of the log file.
 * Returns the parsed array, or [] if the file doesn't exist yet.
 * Throws on any other error (auth, network, malformed JSON, etc).
 */
export async function readLogFile(): Promise<unknown[]> {
  const token    = await getAccessToken();
  const endpoint = `${buildLogPathEndpoint()}:/content`;

  const res = await fetch(endpoint, {
    headers: { Authorization: `Bearer ${token}` },
  });

  // First-run case: log file hasn't been created yet → empty log
  if (res.status === 404) return [];

  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Failed to read invoice log: ${err}`);
  }

  // Empty file → empty log
  const text = await res.text();
  if (!text.trim()) return [];

  try {
    const parsed = JSON.parse(text);
    return Array.isArray(parsed) ? parsed : [];
  } catch (err) {
    // Corrupt file — don't crash the app, return empty and let the
    // next write overwrite it. The original is still in OneDrive
    // version history if the admin needs to recover it.
    console.warn('[graph.readLogFile] Could not parse log JSON:', err);
    return [];
  }
}

/**
 * Overwrite the log file with the given array.
 * Uses the PUT-by-path API which auto-creates the _log folder if missing
 * and creates the file if missing. For small files (<4MB) this is a
 * single request — perfect for our case.
 */
export async function writeLogFile(entries: unknown[]): Promise<void> {
  const token    = await getAccessToken();
  const endpoint = `${buildLogPathEndpoint()}:/content`;

  const body = JSON.stringify(entries, null, 2);

  const res = await fetch(endpoint, {
    method: 'PUT',
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
    },
    body,
  });

  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Failed to write invoice log: ${err}`);
  }
}
// ── Master Tracker (Excel workbook on SharePoint) ────────────────────
// Appends a row to a worksheet in the Master Placements and Invoice Tracker
// workbook when Adrian approves an invoice.
//
// Required env vars:
//   TRACKER_DRIVE_ID  — drive ID where the workbook lives
//                       (may be the same as ONEDRIVE_DRIVE_ID, or different
//                        if the tracker is in a personal OneDrive)
//   TRACKER_FILE_ID   — item ID of the Master Placements and Invoice Tracker.xlsx
//   TRACKER_SHEET     — sheet name to append to (default: "Master Invoice Tracker")
//
// The row is written at the next free row after the sheet's used range, and
// values are aligned to the header row by NAME (so partial data is fine and
// column order does not have to match the code). TRACKER_TABLE is no longer
// used and can be removed from the environment.

/**
 * Append a row of cell values to the tracker workbook.
 * Values are written in left-to-right order; pass them in the column order
 * your tracker expects. Any value type Excel accepts is fine
 * (string, number, boolean, null).
 *
 * Returns the newly-written row range (e.g. "A42:K42") on success.
 */
export async function appendTrackerRow(
  values: (string | number | boolean | null)[],
  record?: Record<string, string | number | boolean | null>,
): Promise<string> {
  const driveId = process.env.TRACKER_DRIVE_ID;
  const fileId  = process.env.TRACKER_FILE_ID;
  const sheet   = process.env.TRACKER_SHEET || 'Master Invoice Tracker';

  if (!driveId || !fileId) {
    throw new Error('Tracker not configured: set TRACKER_DRIVE_ID and TRACKER_FILE_ID.');
  }

  const token = await getAccessToken();
  const table = process.env.TRACKER_TABLE;

  // ── Preferred: write into a formatted table by NAME ──────────────
  // Used when TRACKER_TABLE is set (e.g. "Table14" on MASTER PLACEMENTS).
  // Reading the table's live columns and aligning by header makes the row
  // always the right width, keeps it inside the table (consistent banding),
  // and lets calculated columns (e.g. Year) auto-fill when we send null.
  // When the table spans all the data, the new row lands at the true bottom.
  if (table) {
    const colsEndpoint = `${GRAPH_BASE}/drives/${driveId}/items/${fileId}/workbook/tables/${encodeURIComponent(table)}/columns?$select=name`;
    const colsRes = await fetch(colsEndpoint, { headers: { Authorization: `Bearer ${token}` } });
    if (!colsRes.ok) {
      const err = await colsRes.text();
      throw new Error(`Tracker table columns read failed (table "${table}"): ${colsRes.status} ${err}`);
    }
    const colsData = await colsRes.json();
    const tHeaders: string[] = Array.isArray(colsData.value)
      ? colsData.value.map((c: { name: string }) => c.name)
      : [];

    let rowValues: (string | number | boolean | null)[];
    if (record) {
      const lookup = new Map(
        Object.entries(record).map(([k, v]) => [k.trim().toLowerCase(), v]),
      );
      rowValues = tHeaders.map((h) => {
        const v = lookup.get(String(h).trim().toLowerCase());
        return v === undefined || v === '' ? null : v;
      });
    } else {
      rowValues = tHeaders.map((_, i) => (i < values.length ? values[i] : null));
    }

    const addEndpoint = `${GRAPH_BASE}/drives/${driveId}/items/${fileId}/workbook/tables/${encodeURIComponent(table)}/rows/add`;
    const addRes = await fetch(addEndpoint, {
      method:  'POST',
      headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({ values: [rowValues] }),
    });
    if (!addRes.ok) {
      const err = await addRes.text();
      throw new Error(`Tracker table append failed (${rowValues.length} values to "${table}"): ${addRes.status} ${err}`);
    }
    const addData = await addRes.json();
    return addData.address || `(row added to ${table} at index ${addData.index ?? '?'})`;
  }

  // ── Fallback: no table configured -> append to next free row ─────
  const wsBase = `${GRAPH_BASE}/drives/${driveId}/items/${fileId}/workbook/worksheets/${encodeURIComponent(sheet)}`;

  // 1) Read the header row (row 1) so we can align values to the file's own
  //    column names. This makes the write tolerant of column order, missing
  //    fields, and code/file drift -- we only fill columns that exist.
  const headerRes = await fetch(`${wsBase}/range(address='A1:AZ1')`, {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (!headerRes.ok) {
    const err = await headerRes.text();
    throw new Error(`Tracker header read failed (sheet "${sheet}"): ${headerRes.status} ${err}`);
  }
  const headerData = await headerRes.json();
  const rawHeaders: unknown[] = (headerData.values && headerData.values[0]) || [];
  const headers = rawHeaders.map((h) => (h == null ? '' : String(h)));
  while (headers.length && headers[headers.length - 1].trim() === '') headers.pop();
  if (headers.length === 0) {
    throw new Error(`Tracker header row is empty on sheet "${sheet}".`);
  }

  // 2) Find the next free row from the used range (true bottom of the sheet,
  //    regardless of where any formatted table ends).
  const usedRes = await fetch(`${wsBase}/usedRange(valuesOnly=true)?$select=address,rowCount`, {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (!usedRes.ok) {
    const err = await usedRes.text();
    throw new Error(`Tracker usedRange read failed: ${usedRes.status} ${err}`);
  }
  const used = await usedRes.json();
  let lastRow = 1;
  if (typeof used.address === 'string') {
    const m = used.address.match(/(\d+)\s*$/);
    if (m) lastRow = parseInt(m[1], 10);
  }
  if (typeof used.rowCount === 'number') lastRow = Math.max(lastRow, used.rowCount);
  const nextRow = lastRow + 1;

  // 3) Build the row in the header's column order. Available fields fill in,
  //    everything else is left blank (null).
  let rowValues: (string | number | boolean | null)[];
  if (record) {
    const lookup = new Map(
      Object.entries(record).map(([k, v]) => [k.trim().toLowerCase(), v]),
    );
    rowValues = headers.map((h) => {
      const v = lookup.get(h.trim().toLowerCase());
      return v === undefined || v === '' ? null : v;
    });
  } else {
    rowValues = headers.map((_, i) => (i < values.length ? values[i] : null));
  }

  // 4) Write the single row at the next free row.
  const endCol = columnLetter(headers.length);
  const target = `A${nextRow}:${endCol}${nextRow}`;
  const writeRes = await fetch(`${wsBase}/range(address='${target}')`, {
    method:  'PATCH',
    headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
    body: JSON.stringify({ values: [rowValues] }),
  });
  if (!writeRes.ok) {
    const err = await writeRes.text();
    throw new Error(`Tracker row write failed (${rowValues.length} values to ${target}): ${writeRes.status} ${err}`);
  }
  return `${sheet}!${target}`;
}

// ── Update an existing tracker row (used on resend) ──────────────────
// Finds the row previously written for this invoice — matched by Candidate
// Name (+ Bank Info) — and overwrites the data columns with corrected values
// instead of appending a duplicate. Workflow-status columns and any column we
// don't have a value for are left untouched, so manual edits in the sheet
// survive. Falls back to appending if no matching row is found (e.g. the row
// was deleted, or the correction changed the candidate name itself).
const PRESERVE_ON_UPDATE = new Set(['pending/received', 'recruiter payment']);

// ── Tolerant matching so we update an existing tracker row instead of
// duplicating it, even when the existing row's text is formatted slightly
// differently (extra spaces, commas, periods, "N.A.", or "Last, First").
function normTrackerText(v: unknown): string {
  return (v == null ? '' : String(v))
    .toLowerCase()
    .replace(/[^a-z0-9 ]+/g, ' ') // drop punctuation: commas, periods, slashes…
    .replace(/\s+/g, ' ')
    .trim();
}
// Names are compared as a sorted token set so "Kudron, Cade" === "Cade Kudron".
function normTrackerName(v: unknown): string {
  return normTrackerText(v).split(' ').filter(Boolean).sort().join(' ');
}

// Find the existing data-row index (0-based) for this candidate, or -1.
//   1) exact-ish candidate + bank match, else
//   2) if exactly ONE row has this candidate (bank text just differs), use it.
// When several rows share the name and none match the bank, return -1 (append)
// rather than risk overwriting a different placement.
function matchTrackerRowIndex(
  dataRows: unknown[][],
  nameIdx: number | undefined,
  bankIdx: number | undefined,
  rawName: unknown,
  rawBank: unknown,
): number {
  const wantName = normTrackerName(rawName);
  const wantBank = normTrackerText(rawBank);
  if (nameIdx == null || !wantName) return -1;

  let strict = -1;
  if (bankIdx != null && wantBank) {
    for (let r = 0; r < dataRows.length; r++) {
      if (normTrackerName(dataRows[r][nameIdx]) === wantName &&
          normTrackerText(dataRows[r][bankIdx]) === wantBank) strict = r;
    }
    if (strict !== -1) return strict;
  }

  const byName: number[] = [];
  for (let r = 0; r < dataRows.length; r++) {
    if (normTrackerName(dataRows[r][nameIdx]) === wantName) byName.push(r);
  }
  return byName.length === 1 ? byName[0] : -1;
}


export async function upsertTrackerRow(
  values: (string | number | boolean | null)[],
  record: Record<string, string | number | boolean | null>,
): Promise<string> {
  const driveId = process.env.TRACKER_DRIVE_ID;
  const fileId  = process.env.TRACKER_FILE_ID;
  const sheet   = process.env.TRACKER_SHEET || 'Master Invoice Tracker';
  if (!driveId || !fileId) {
    throw new Error('Tracker not configured: set TRACKER_DRIVE_ID and TRACKER_FILE_ID.');
  }

  const token  = await getAccessToken();

  // ── Preferred: locate + update the row INSIDE the formatted table ──
  // The append path writes via TRACKER_TABLE, so the resend update must read
  // and patch the SAME table — otherwise it would scan a worksheet by name
  // (which may not exist / not be the table's sheet) and silently fail.
  const table = process.env.TRACKER_TABLE;
  if (table) {
    return upsertTrackerRowInTable(driveId, fileId, table, token, record);
  }

  const wsBase = `${GRAPH_BASE}/drives/${driveId}/items/${fileId}/workbook/worksheets/${encodeURIComponent(sheet)}`;

  // Read the whole used range (headers + data) so we can locate the row.
  const usedRes = await fetch(`${wsBase}/usedRange(valuesOnly=true)?$select=address,values`, {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (!usedRes.ok) {
    const err = await usedRes.text();
    throw new Error(`Tracker usedRange read failed: ${usedRes.status} ${err}`);
  }
  const used = await usedRes.json();
  const grid: unknown[][] = Array.isArray(used.values) ? used.values : [];
  if (grid.length < 2) {
    // No data rows yet — nothing to update, so append instead.
    return appendTrackerRow(values, record);
  }

  // First row number of the used range (data normally starts at row 1).
  let firstRow = 1;
  if (typeof used.address === 'string') {
    const a = used.address.split('!').pop() || '';
    const m = a.match(/^[A-Z]+(\d+)/);
    if (m) firstRow = parseInt(m[1], 10);
  }

  const headers = (grid[0] as unknown[]).map((h) => (h == null ? '' : String(h)));
  const headerIdx = new Map<string, number>();
  headers.forEach((h, i) => headerIdx.set(h.trim().toLowerCase(), i));

  const recGet = (header: string): string | number | boolean | null | undefined => {
    const k = header.trim().toLowerCase();
    for (const [rk, rv] of Object.entries(record)) {
      if (rk.trim().toLowerCase() === k) return rv;
    }
    return undefined;
  };

  const nameIdx  = headerIdx.get('candidate name');
  const bankIdx  = headerIdx.get('bank info');

  // Tolerant match over the data rows (grid minus the header row).
  const dataIdx  = matchTrackerRowIndex(grid.slice(1), nameIdx, bankIdx, recGet('Candidate Name'), recGet('Bank Info'));
  const matchRow = dataIdx === -1 ? -1 : firstRow + 1 + dataIdx; // 1-based worksheet row

  if (matchRow === -1) {
    return appendTrackerRow(values, record);
  }

  // Merge: overwrite data columns with corrected values; keep workflow-status
  // columns and anything we don't have a value for.
  const existingRow = grid[matchRow - firstRow] as unknown[];
  const newRow = headers.map((h, i) => {
    const key      = h.trim().toLowerCase();
    const existing = (existingRow[i] ?? null) as string | number | boolean | null;
    if (PRESERVE_ON_UPDATE.has(key)) return existing;
    const rv = recGet(h);
    if (rv === undefined || rv === null || rv === '') return existing;
    return rv;
  });

  const endCol = columnLetter(headers.length);
  const target = `A${matchRow}:${endCol}${matchRow}`;
  const writeRes = await fetch(`${wsBase}/range(address='${target}')`, {
    method:  'PATCH',
    headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
    body: JSON.stringify({ values: [newRow] }),
  });
  if (!writeRes.ok) {
    const err = await writeRes.text();
    throw new Error(`Tracker row update failed (${target}): ${writeRes.status} ${err}`);
  }
  return `${sheet}!${target} (updated)`;
}

// Locate and update a row inside the configured table (TRACKER_TABLE),
// matched by Candidate Name (+ Bank Info). Falls back to appending (also via
// the table) when no matching row is found. Mirrors appendTrackerRow's table
// path so first-send and resend always touch the same place.
async function upsertTrackerRowInTable(
  driveId: string,
  fileId:  string,
  table:   string,
  token:   string,
  record:  Record<string, string | number | boolean | null>,
): Promise<string> {
  const tBase = `${GRAPH_BASE}/drives/${driveId}/items/${fileId}/workbook/tables/${encodeURIComponent(table)}`;

  const hdrRes = await fetch(`${tBase}/headerRowRange?$select=values`, {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (!hdrRes.ok) {
    throw new Error(`Tracker table header read failed (table "${table}"): ${hdrRes.status} ${await hdrRes.text()}`);
  }
  const hdr = await hdrRes.json();
  const headers: string[] = (((hdr.values && hdr.values[0]) || []) as unknown[])
    .map((h) => (h == null ? '' : String(h)));
  if (headers.length === 0) throw new Error(`Tracker table "${table}" has no header row.`);

  const bodyRes = await fetch(`${tBase}/dataBodyRange?$select=address,values`, {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (!bodyRes.ok) {
    throw new Error(`Tracker table data read failed (table "${table}"): ${bodyRes.status} ${await bodyRes.text()}`);
  }
  const body = await bodyRes.json();
  const rows: unknown[][] = Array.isArray(body.values) ? body.values : [];
  if (rows.length === 0) {
    // No data rows yet → append instead of updating.
    return appendTrackerRow([], record);
  }

  const headerIdx = new Map<string, number>();
  headers.forEach((h, i) => headerIdx.set(h.trim().toLowerCase(), i));
  const recGet = (header: string): string | number | boolean | null | undefined => {
    const k = header.trim().toLowerCase();
    for (const [rk, rv] of Object.entries(record)) {
      if (rk.trim().toLowerCase() === k) return rv;
    }
    return undefined;
  };

  const nameIdx  = headerIdx.get('candidate name');
  const bankIdx  = headerIdx.get('bank info');

  // Tolerant match (handles formatting differences); -1 → append a new row.
  const matchIndex = matchTrackerRowIndex(rows, nameIdx, bankIdx, recGet('Candidate Name'), recGet('Bank Info'));
  if (matchIndex === -1) {
    // No existing row for this candidate + bank → append a fresh one.
    return appendTrackerRow([], record);
  }

  // Merge: overwrite data columns with corrected values; keep workflow-status
  // columns (PRESERVE_ON_UPDATE) and anything we don't have a value for.
  const existingRow = rows[matchIndex] as (string | number | boolean | null)[];
  const newRow = headers.map((h, i) => {
    const key      = h.trim().toLowerCase();
    const existing = (existingRow[i] ?? null) as string | number | boolean | null;
    if (PRESERVE_ON_UPDATE.has(key)) return existing;
    const rv = recGet(h);
    if (rv === undefined || rv === null || rv === '') return existing;
    return rv;
  });

  // Derive the worksheet + absolute range for the matched row from the data
  // body's address (e.g. "Sheet1!A2:R57"), so we patch exactly that row.
  const addr = String(body.address || '');
  const bang = addr.lastIndexOf('!');
  let sheetName = bang >= 0 ? addr.slice(0, bang) : (process.env.TRACKER_SHEET || 'Master Invoice Tracker');
  if (sheetName.startsWith("'") && sheetName.endsWith("'")) {
    sheetName = sheetName.slice(1, -1).replace(/''/g, "'");
  }
  const cells     = bang >= 0 ? addr.slice(bang + 1) : 'A1:A1';
  const startCell = cells.split(':')[0];
  const endCell   = cells.split(':')[1] || startCell;
  const startRow  = parseInt((startCell.match(/\d+/) || ['1'])[0], 10);
  const startCol  = (startCell.match(/^[A-Z]+/) || ['A'])[0];
  const endCol    = (endCell.match(/^[A-Z]+/)   || ['A'])[0];
  const targetRow = startRow + matchIndex;
  const target    = `${startCol}${targetRow}:${endCol}${targetRow}`;

  const wsBase = `${GRAPH_BASE}/drives/${driveId}/items/${fileId}/workbook/worksheets/${encodeURIComponent(sheetName)}`;
  const writeRes = await fetch(`${wsBase}/range(address='${target}')`, {
    method:  'PATCH',
    headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
    body: JSON.stringify({ values: [newRow] }),
  });
  if (!writeRes.ok) {
    throw new Error(`Tracker table row update failed (${target}): ${writeRes.status} ${await writeRes.text()}`);
  }
  return `${sheetName}!${target} (updated in ${table})`;
}

/** Convert a 1-based column number to its Excel letter (1→A, 27→AA, etc.). */
function columnLetter(n: number): string {
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || 'A';
}

// ── Loxo draft store ──────────────────────────────────────────────────
// Saves pending Loxo-sourced invoice drafts to:
//   EES Placements/_log/loxo_drafts.json

const LOXO_DRAFTS_FILE = 'loxo_drafts.json';

function buildLoxoDraftsEndpoint(): string {
  const path = `EES Placements/${LOG_FOLDER_NAME}/${LOXO_DRAFTS_FILE}`;
  return `${buildDriveBaseEndpoint()}/root:/${encodeURI(path)}`;
}

export async function readLoxoDrafts(): Promise<unknown[]> {
  const token    = await getAccessToken();
  const endpoint = `${buildLoxoDraftsEndpoint()}:/content`;
  const res = await fetch(endpoint, { headers: { Authorization: `Bearer ${token}` } });
  if (res.status === 404) return [];
  if (!res.ok) { const e = await res.text(); throw new Error(`Failed to read loxo_drafts: ${e}`); }
  const text = await res.text();
  if (!text.trim()) return [];
  try { const p = JSON.parse(text); return Array.isArray(p) ? p : []; }
  catch { return []; }
}

export async function writeLoxoDrafts(drafts: unknown[]): Promise<void> {
  const token    = await getAccessToken();
  const endpoint = `${buildLoxoDraftsEndpoint()}:/content`;
  const res = await fetch(endpoint, {
    method: 'PUT',
    headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
    body: JSON.stringify(drafts, null, 2),
  });
  if (!res.ok) { const e = await res.text(); throw new Error(`Failed to write loxo_drafts: ${e}`); }
}
// ── Auth credential overrides (JSON file in OneDrive/SharePoint) ──────
// Password resets can't be written back to environment variables at
// runtime, so any password the user sets through the portal is persisted
// here instead:
//   EES Placements/_log/auth_credentials.json
//
// Shape: { [username: string]: { passwordHash: string; updatedAt: string } }
//
// The login route reads this file first and falls back to the env-var hash
// when a username has no override. SharePoint version history doubles as a
// free backup if the file is ever corrupted.

const AUTH_CREDENTIALS_FILE = 'auth_credentials.json';

export interface StoredCredential {
  passwordHash: string;
  updatedAt:    string;
}

export type AuthCredentialStore = Record<string, StoredCredential>;

function buildAuthCredentialsEndpoint(): string {
  const path = `EES Placements/${LOG_FOLDER_NAME}/${AUTH_CREDENTIALS_FILE}`;
  return `${buildDriveBaseEndpoint()}/root:/${encodeURI(path)}`;
}

/**
 * Read the credential-override store.
 * Returns {} if the file does not exist yet or cannot be parsed.
 */
export async function readAuthCredentials(): Promise<AuthCredentialStore> {
  const token    = await getAccessToken();
  const endpoint = `${buildAuthCredentialsEndpoint()}:/content`;

  const res = await fetch(endpoint, {
    headers: { Authorization: `Bearer ${token}` },
    cache: 'no-store',
  });

  if (res.status === 404) return {};
  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Failed to read auth credentials: ${err}`);
  }

  const text = await res.text();
  if (!text.trim()) return {};

  try {
    const parsed = JSON.parse(text);
    return parsed && typeof parsed === 'object' && !Array.isArray(parsed)
      ? (parsed as AuthCredentialStore)
      : {};
  } catch (err) {
    console.warn('[graph.readAuthCredentials] Could not parse credentials JSON:', err);
    return {};
  }
}

/**
 * Overwrite the credential-override store.
 * Creates the _log folder and file on first write.
 */
export async function writeAuthCredentials(store: AuthCredentialStore): Promise<void> {
  const token    = await getAccessToken();
  const endpoint = `${buildAuthCredentialsEndpoint()}:/content`;

  const res = await fetch(endpoint, {
    method: 'PUT',
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify(store, null, 2),
  });

  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Failed to write auth credentials: ${err}`);
  }
}
