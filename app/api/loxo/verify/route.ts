// app/api/loxo/verify/route.ts
// Verifies whether placement IDs still exist in Loxo.
// Used to detect placements that were deleted/removed on the Loxo side
// after a draft was already created in this system — those drafts get
// moved to the "Deleted" section instead of still showing as placed.
//
// GET /api/loxo/verify?ids=123,456,789
//   → { ok: true, removed: number[], existing: number[], unknown: number[] }
//
// IMPORTANT: only an explicit 404 from Loxo counts as "removed".
// Any other failure (timeout, 500, auth) goes into `unknown` so a
// transient Loxo outage can never accidentally mark real placements
// as deleted.

import { NextRequest, NextResponse } from 'next/server';
import { getPlacement } from '@/lib/loxo';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

const MAX_IDS = 50;

export async function GET(request: NextRequest) {
  if (!process.env.LOXO_API_KEY) {
    return NextResponse.json({ error: 'LOXO_API_KEY not configured' }, { status: 500 });
  }

  const idsParam = request.nextUrl.searchParams.get('ids') || '';
  const ids = idsParam
    .split(',')
    .map((s) => Number(s.trim()))
    .filter((n) => Number.isFinite(n) && n > 0)
    .slice(0, MAX_IDS);

  if (ids.length === 0) {
    return NextResponse.json({ error: 'No valid ids provided. Use ?ids=1,2,3' }, { status: 400 });
  }

  const removed:  number[] = [];
  const existing: number[] = [];
  const unknown:  number[] = [];

  const results = await Promise.allSettled(ids.map((id) => getPlacement(id)));

  results.forEach((result, i) => {
    const id = ids[i];
    if (result.status === 'fulfilled') {
      existing.push(id);
      return;
    }
    const msg = result.reason instanceof Error ? result.reason.message : String(result.reason);
    // loxoGet errors look like: "Loxo GET /placements/123 → 404: ..."
    if (/→\s*404\b/.test(msg) || /→\s*410\b/.test(msg)) {
      removed.push(id);
    } else {
      unknown.push(id);
      console.warn(`[loxo/verify] could not verify placement ${id}:`, msg);
    }
  });

  return NextResponse.json({ ok: true, removed, existing, unknown });
}