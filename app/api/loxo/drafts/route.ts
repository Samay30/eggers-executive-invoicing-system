// app/api/loxo/drafts/route.ts
// Stores and retrieves Loxo-sourced invoice drafts as a JSON file in OneDrive.
// Separate from the approval log — these are pending drafts, not completed approvals.
//
// GET  /api/loxo/drafts          → { drafts: LoxoDraft[] }
// POST /api/loxo/drafts          → append a new draft (called by webhook)
// PUT  /api/loxo/drafts          → body: { id, updates } → update a draft's status/data

import { NextRequest, NextResponse } from 'next/server';
import { readLoxoDrafts, writeLoxoDrafts } from '@/lib/graph';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

export async function GET() {
  try {
    const drafts = await readLoxoDrafts();
    return NextResponse.json({ drafts });
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    if (msg.includes('not configured')) return NextResponse.json({ drafts: [], warning: msg });
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}

export async function POST(req: NextRequest) {
  let body: unknown;
  try { body = await req.json(); } catch {
    return NextResponse.json({ error: 'Invalid JSON' }, { status: 400 });
  }
  try {
    const drafts = await readLoxoDrafts();
    const next   = [...drafts, body];
    await writeLoxoDrafts(next);
    return NextResponse.json({ ok: true });
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}

export async function PUT(req: NextRequest) {
  let body: { id: string; updates: Record<string, unknown> };
  try { body = await req.json(); } catch {
    return NextResponse.json({ error: 'Invalid JSON' }, { status: 400 });
  }
  try {
    const drafts = await readLoxoDrafts();
    const next = (drafts as Record<string, unknown>[]).map((d) => {
      if (d.id !== body.id) return d;
      const merged = { ...d, ...body.updates };
      // Stamp deletedAt server-side so the scan can tell whether a later
      // Loxo edit happened AFTER the deletion (which restores the draft).
      if (body.updates.deleted === true && d.deleted !== true) {
        merged.deletedAt = new Date().toISOString();
      }
      if (body.updates.deleted === false) {
        merged.deletedAt = undefined;
      }
      return merged;
    });
    await writeLoxoDrafts(next);
    return NextResponse.json({ ok: true });
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}