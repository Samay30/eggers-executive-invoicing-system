// lib/graph.ts
// Microsoft Graph API client for OneDrive integration.
// Navigates to: Eggers Executive Search > Documents > EES Placements
// and lists all files containing "Placement_Invoice" in the filename.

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
 * Folder containing per-submitter subfolders. On the SharePoint site this is
 *   Shared Documents / EES Placements / New Placement Form Process
 * The path is appended after `:/` to the drive base.
 *
 * Override with ONEDRIVE_PLACEMENTS_PATH env var if your tenant has it elsewhere.
 */
function getPlacementsBasePath(): string {
  return (
    process.env.ONEDRIVE_PLACEMENTS_PATH ||
    'EES Placements/New Placement Form Process'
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

/**
 * Lists every Excel file under each per-submitter subfolder of
 *   {placementsBasePath}/{submitter folder}/*.xlsx
 *
 * Returns a flat list, with each file tagged with its submitter folder name.
 *
 * Two strategies — we try the simpler one (folder ID) first; if that's not
 * configured, we walk by path from the site root.
 */
export async function listInvoiceFiles(): Promise<OneDriveFile[]> {
  const driveBase = buildDriveBaseEndpoint();
  const folderId  = process.env.ONEDRIVE_PLACEMENTS_FOLDER_ID;

  // Step 1: list subfolders inside "New Placement Form Process"
  const subfoldersEndpoint = folderId
    ? `${driveBase}/items/${folderId}/children?$select=id,name,folder`
    : `${driveBase}/root:/${encodeURI(getPlacementsBasePath())}:/children?$select=id,name,folder`;

  let subfolders: GraphItem[];
  try {
    subfolders = await graphGet(subfoldersEndpoint);
  } catch (err) {
    // Surface the underlying error message so the UI shows something useful
    throw new Error(`Could not open the Placements folder. ${err instanceof Error ? err.message : err}`);
  }

  const submitterFolders = subfolders.filter((i) => i.folder !== undefined);

  // Step 2: list xlsx files in each submitter folder, tag with folder name
  const results: OneDriveFile[] = [];
  for (const folder of submitterFolders) {
    const childrenEndpoint = `${driveBase}/items/${folder.id}/children?$select=id,name,size,createdDateTime,lastModifiedDateTime,webUrl,file`;
    let items: GraphItem[];
    try {
      items = await graphGet(childrenEndpoint);
    } catch (err) {
      console.warn(`[listInvoiceFiles] could not list folder "${folder.name}":`, err);
      continue;
    }
    for (const it of items) {
      if (!it.file) continue;
      const nameLower = it.name.toLowerCase();
      if (!nameLower.endsWith('.xlsx') && !nameLower.endsWith('.xls')) continue;
      results.push({
        id:                   it.id,
        name:                 it.name,
        size:                 it.size || 0,
        createdDateTime:      it.createdDateTime || '',
        lastModifiedDateTime: it.lastModifiedDateTime || '',
        webUrl:               it.webUrl || '',
        submitterFolder:      folder.name,
      });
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
//   TRACKER_SHEET     — sheet name to append to (default: "Sheet1")
//   TRACKER_TABLE     — OPTIONAL formatted-table name; if set, we use the
//                       Tables API (cleaner — auto-extends formulas etc).
//                       If unset, we fall back to writing the next free row.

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
  const table   = process.env.TRACKER_TABLE;

  if (!driveId || !fileId) {
    throw new Error('Tracker not configured: set TRACKER_DRIVE_ID and TRACKER_FILE_ID.');
  }

  const token = await getAccessToken();

  // ── Strategy A: formatted table -> use the Tables API ────────────
  // Preferred: tables auto-extend formatting and named ranges.
  //
  // The rows/add API writes by POSITION, and the values array MUST be
  // exactly as wide as the table or Graph returns a 400 ("number of rows
  // or columns ... doesn't match the dimensions of the range"). To make
  // that impossible, when a `record` (header -> value) is supplied we
  // read the table's live columns and build the row in the file's own
  // column order, padding any unmatched column with null. This tolerates
  // column reordering, extra columns, and code/file drift.
  if (table) {
    let rowValues = values;

    if (record) {
      const colsEndpoint = `${GRAPH_BASE}/drives/${driveId}/items/${fileId}/workbook/tables/${encodeURIComponent(table)}/columns?$select=name`;
      const colsRes = await fetch(colsEndpoint, { headers: { Authorization: `Bearer ${token}` } });
      if (!colsRes.ok) {
        const err = await colsRes.text();
        throw new Error(`Tracker columns read failed: ${colsRes.status} ${err}`);
      }
      const colsData = await colsRes.json();
      const headers: string[] = Array.isArray(colsData.value)
        ? colsData.value.map((c: { name: string }) => c.name)
        : [];

      const lookup = new Map(
        Object.entries(record).map(([k, v]) => [k.trim().toLowerCase(), v]),
      );
      rowValues = headers.map((h) => {
        const v = lookup.get(String(h).trim().toLowerCase());
        return v === undefined || v === '' ? null : v;
      });
    }

    const endpoint = `${GRAPH_BASE}/drives/${driveId}/items/${fileId}/workbook/tables/${encodeURIComponent(table)}/rows/add`;
    const res = await fetch(endpoint, {
      method:  'POST',
      headers: {
        Authorization:  `Bearer ${token}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ values: [rowValues] }),
    });
    if (!res.ok) {
      const err = await res.text();
      throw new Error(`Tracker table append failed (${rowValues.length} values sent): ${res.status} ${err}`);
    }
    const data = await res.json();
    // Tables API returns an `index` and a range like A42:K42 via `address`
    return data.address || `(row added at index ${data.index ?? '?'})`;
  }

  // ── Strategy B: no table, write to next free row on the sheet ────
  // We need to know which row is the next blank one. Read the usedRange
  // address, parse out the last row, then write to row+1.
  const usedRangeEndpoint = `${GRAPH_BASE}/drives/${driveId}/items/${fileId}/workbook/worksheets/${encodeURIComponent(sheet)}/usedRange(valuesOnly=true)?$select=address,rowCount`;
  const usedRangeRes = await fetch(usedRangeEndpoint, {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (!usedRangeRes.ok) {
    const err = await usedRangeRes.text();
    throw new Error(`Tracker usedRange read failed: ${usedRangeRes.status} ${err}`);
  }
  const usedRange = await usedRangeRes.json();

  // address looks like "Sheet1!A1:K42" — extract the trailing row number
  let nextRow = 2;
  if (typeof usedRange.address === 'string') {
    const match = usedRange.address.match(/[A-Z]+(\d+)\s*$/);
    if (match) nextRow = parseInt(match[1], 10) + 1;
  }
  if (typeof usedRange.rowCount === 'number') {
    nextRow = Math.max(nextRow, usedRange.rowCount + 1);
  }

  // Build the target range, e.g. "A42:K42" for 11 columns starting at A
  const colCount   = values.length;
  const startCol   = 'A';
  const endCol     = columnLetter(colCount);
  const targetRange = `${startCol}${nextRow}:${endCol}${nextRow}`;

  const writeEndpoint = `${GRAPH_BASE}/drives/${driveId}/items/${fileId}/workbook/worksheets/${encodeURIComponent(sheet)}/range(address='${targetRange}')`;
  const writeRes = await fetch(writeEndpoint, {
    method:  'PATCH',
    headers: {
      Authorization:  `Bearer ${token}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({ values: [values] }),
  });
  if (!writeRes.ok) {
    const err = await writeRes.text();
    throw new Error(`Tracker row write failed: ${writeRes.status} ${err}`);
  }
  return targetRange;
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