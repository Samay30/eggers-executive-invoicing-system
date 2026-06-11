// scripts/test-append.mjs
// Injects ONE sample row into the tracker's Table1 to verify the write path
// end to end (auth + drive + file + table). Use against your TEST file only.
//
// Run from the project root after setting TRACKER_* in .env:
//   node scripts/test-append.mjs
//
// The sample row is clearly labelled "ZZZ TEST - delete me" so you can find
// and remove it afterwards.

import { readFileSync } from 'node:fs';

for (const f of ['.env', '.env.local']) {
  try {
    for (const line of readFileSync(f, 'utf8').split('\n')) {
      const m = line.match(/^\s*([A-Z0-9_]+)\s*=\s*(.*)\s*$/);
      if (!m) continue;
      let v = m[2].trim();
      if ((v.startsWith('"') && v.endsWith('"')) || (v.startsWith("'") && v.endsWith("'"))) v = v.slice(1, -1);
      if (!(m[1] in process.env)) process.env[m[1]] = v;
    }
  } catch { /* not present */ }
}

const GRAPH = 'https://graph.microsoft.com/v1.0';
const driveId = process.env.TRACKER_DRIVE_ID;
const fileId  = process.env.TRACKER_FILE_ID;
const table   = process.env.TRACKER_TABLE || 'Table1';

if (!driveId || !fileId) { console.error('Set TRACKER_DRIVE_ID and TRACKER_FILE_ID in .env'); process.exit(1); }

// Sample row in the exact A..R column order of the Master Invoice Tracker.
const today = new Date();
const d = `${String(today.getMonth() + 1).padStart(2, '0')}/${String(today.getDate()).padStart(2, '0')}/${today.getFullYear()}`;
const sampleRow = [
  today.getFullYear(),          // A Year
  d,                            // B Candidate Placement Form Received
  d,                            // C Invoice Sent Date
  d,                            // D Start Date
  'ZZZ TEST - delete me',       // E Candidate Name
  'Test Bank',                  // F Bank Info
  'Sent and Pending',           // G Pending/Received
  12345,                        // H Invoice Amount
  'Test Position',              // I Position Title
  'Test Recruiter',             // J Candidate Recruiter
  null,                         // K Client Recruiter
  'Not Paid',                   // L Recruiter Payment
  100000,                       // M Base
  null,                         // N Bonus
  100000,                       // O Total Billable Comp
  0.25,                         // P Fee %
  null,                         // Q Additional 3rd Party Fee %
  'Omaha, NE',                  // R Location
];

async function token() {
  const { AZURE_TENANT_ID, AZURE_CLIENT_ID, AZURE_CLIENT_SECRET } = process.env;
  const res = await fetch(`https://login.microsoftonline.com/${AZURE_TENANT_ID}/oauth2/v2.0/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      grant_type: 'client_credentials',
      client_id: AZURE_CLIENT_ID,
      client_secret: AZURE_CLIENT_SECRET,
      scope: 'https://graph.microsoft.com/.default',
    }),
  });
  if (!res.ok) throw new Error(`Token request failed: ${await res.text()}`);
  return (await res.json()).access_token;
}

(async () => {
  const tok = await token();
  const res = await fetch(`${GRAPH}/drives/${driveId}/items/${fileId}/workbook/tables/${encodeURIComponent(table)}/rows/add`, {
    method: 'POST',
    headers: { Authorization: `Bearer ${tok}`, 'Content-Type': 'application/json' },
    body: JSON.stringify({ values: [sampleRow] }),
  });
  if (!res.ok) throw new Error(`Append failed: ${res.status} ${await res.text()}`);
  const data = await res.json();
  console.log('\nSUCCESS. Row added at:', data.index !== undefined ? `index ${data.index}` : '(see file)');
  console.log('Open the TEST file and look for the "ZZZ TEST - delete me" row, then delete it.\n');
})().catch((e) => { console.error('\nERROR:', e.message); process.exit(1); });
