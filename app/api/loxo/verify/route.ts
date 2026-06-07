// app/api/loxo/verify/route.ts
// Verifies whether placement IDs are still valid in Loxo.
// "Valid" means BOTH:
//   1. the placement record still exists (not deleted in Loxo), AND
//   2. the candidate is CURRENTLY in a Hired/Placed stage on that job
//      (a placement record outlives accidental stage moves — someone
//      briefly moved to Hired then back to Rejected leaves the record
//      behind, which is how wrong candidates end up looking placed).
//
// GET /api/loxo/verify?ids=123,456,789
//   → { ok: true, removed: number[], notHired: number[], existing: number[], unknown: number[] }
//
// IMPORTANT: only positive evidence lands an id in `removed` (404 on the
// placement) or `notHired` (explicit non-hired stage / candidacy 404).
// Any other failure goes into `unknown` so a transient Loxo outage can
// never accidentally flag real placements.

import { NextRequest, NextResponse } from 'next/server';
import { getPlacement, checkPlacementHired } from '@/lib/loxo';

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
  const notHired: number[] = [];
  const existing: number[] = [];
  const unknown:  number[] = [];

  await Promise.all(ids.map(async (id) => {
    let placement;
    try {
      placement = await getPlacement(id);
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      // loxoGet errors look like: "Loxo GET /placements/123 → 404: ..."
      if (/→\s*404\b/.test(msg) || /→\s*410\b/.test(msg)) {
        removed.push(id);
      } else {
        unknown.push(id);
        console.warn(`[loxo/verify] could not verify placement ${id}:`, msg);
      }
      return;
    }

    // Placement record exists — is the candidate still actually hired?
    const check = await checkPlacementHired({
      id,
      job_id:    placement.job_id,
      person_id: placement.person_id,
    });
    if (check.verdict === 'not_hired') {
      console.log(`[loxo/verify] placement ${id}: candidate not currently hired — ${check.detail}`);
      notHired.push(id);
    } else if (check.verdict === 'hired') {
      existing.push(id);
    } else {
      existing.push(id); // unknown stage → keep, never flag on guesswork
      console.log(`[loxo/verify] placement ${id}: stage unknown (${check.detail}) — keeping`);
    }
  }));

  return NextResponse.json({ ok: true, removed, notHired, existing, unknown });
}