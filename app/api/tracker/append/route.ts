// app/api/tracker/append/route.ts
// Approver-only. Appends a row to the Master Placements and Invoice Tracker
// when Adrian approves an invoice. Returns the written range on success
// or a clear error so the UI can show "tracker write failed".

import { NextRequest, NextResponse } from 'next/server';
import { getSession } from '@/lib/auth';
import { appendTrackerRow, upsertTrackerRow } from '@/lib/graph';
import { buildTrackerRow, buildTrackerRecord, summariseTrackerRow } from '@/lib/tracker';
import { PlacementInvoice, RecruiterCommission } from '@/lib/types';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

export async function POST(request: NextRequest) {
  const session = getSession();
  if (!session) {
    return NextResponse.json({ error: 'Unauthorized' }, { status: 401 });
  }
  if (session.role !== 'approver') {
    return NextResponse.json(
      { error: 'Only the approver can write to the tracker.' },
      { status: 403 }
    );
  }

  let invoice: PlacementInvoice;
  let commissions: RecruiterCommission[] = [];
  let mode: 'append' | 'upsert' = 'append';
  try {
    const body = await request.json();
    invoice = body.invoice;
    if (!invoice || typeof invoice !== 'object') throw new Error('missing invoice');
    if (Array.isArray(body.commissions)) commissions = body.commissions;
    if (body.mode === 'upsert') mode = 'upsert';
  } catch {
    return NextResponse.json({ error: 'Invalid request body' }, { status: 400 });
  }

  // Short-circuit if tracker isn't configured — don't error out, just
  // return skipped=true so the approve flow keeps moving.
  if (!process.env.TRACKER_DRIVE_ID || !process.env.TRACKER_FILE_ID) {
    return NextResponse.json({
      ok:      false,
      skipped: true,
      reason:  'Tracker not configured (set TRACKER_DRIVE_ID and TRACKER_FILE_ID)',
    });
  }

  const values  = buildTrackerRow(invoice, commissions);
  const record  = buildTrackerRecord(invoice, commissions);
  const summary = summariseTrackerRow(invoice);

  try {
    const range = mode === 'upsert'
      ? await upsertTrackerRow(values, record)
      : await appendTrackerRow(values, record);
    return NextResponse.json({ ok: true, range, summary, mode });
  } catch (err) {
    const message = err instanceof Error ? err.message : 'Unknown error';
    console.error('[tracker/append]', message);
    return NextResponse.json({ ok: false, error: message }, { status: 500 });
  }
}