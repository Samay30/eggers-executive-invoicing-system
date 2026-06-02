// app/api/log/route.ts
// Approval log read/append endpoint, backed by a JSON file in OneDrive.
//
// GET   /api/log         → returns { entries: LogEntry[] }
// POST  /api/log         → body: LogEntry  → appends to the log
//
// Both routes go through Microsoft Graph (lib/graph.ts). The log file
// lives at:  EES Placements / _log / invoice_log.json

import { NextRequest, NextResponse } from 'next/server';
import { readLogFile, writeLogFile } from '@/lib/graph';
import { isLogEntry, sanitizeLogEntries, LogEntry } from '@/lib/log';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

// ── GET — read the full log ───────────────────────────────────────────

export async function GET() {
  try {
    const raw     = await readLogFile();
    const entries = sanitizeLogEntries(raw);
    return NextResponse.json({ entries });
  } catch (error) {
    const message = error instanceof Error ? error.message : 'Unknown error';

    // If Azure isn't configured (dev mode without credentials), return
    // an empty log instead of crashing so the app still works locally.
    if (message.includes('not configured')) {
      return NextResponse.json({ entries: [], warning: message });
    }

    console.error('[api/log GET]', message);
    return NextResponse.json({ error: message }, { status: 500 });
  }
}

// ── POST — append one entry to the log ────────────────────────────────
// Reads the current log, appends, and writes the whole thing back.
// For a single user this race-free model is fine; a multi-user future
// would need optimistic concurrency (eTag header on PUT).

export async function POST(req: NextRequest) {
  let body: unknown;
  try {
    body = await req.json();
  } catch {
    return NextResponse.json({ error: 'Invalid JSON body' }, { status: 400 });
  }

  if (!isLogEntry(body)) {
    return NextResponse.json(
      { error: 'Body does not match LogEntry shape' },
      { status: 400 }
    );
  }

  try {
    const raw      = await readLogFile();
    const existing = sanitizeLogEntries(raw);

    // Append (allow duplicates by design — we want to see re-approvals
    // in the history, and indexByFileId already keeps the latest).
    const next: LogEntry[] = [...existing, body];

    await writeLogFile(next);
    return NextResponse.json({ ok: true, entry: body });
  } catch (error) {
    const message = error instanceof Error ? error.message : 'Unknown error';
    console.error('[api/log POST]', message);
    return NextResponse.json({ error: message }, { status: 500 });
  }
}
