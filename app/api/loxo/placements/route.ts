// app/api/loxo/placements/route.ts
// Lists placed candidates from the last 30 days whose invoices haven't been sent yet.
// "Not sent" = not in the approved drafts stored in OneDrive (checked client-side in the UI).
// Uses cursor-based pagination (scroll_id). page/per_page cause a 422 — do not use them.
//
// GET /api/loxo/placements
// GET /api/loxo/placements?scroll_id=<cursor>   — next page
// GET /api/loxo/placements?days=60              — override lookback (default 30)

import { NextRequest, NextResponse } from 'next/server';
import { checkPlacementHired } from '@/lib/loxo';

const AGENCY_SLUG = process.env.LOXO_AGENCY_SLUG ?? 'eggers-executive-search';
const BASE        = `https://pod4.app.loxo.co/api/${AGENCY_SLUG}`;

interface LoxoPlacementSummary {
  id:           number;
  job_id?:      number;
  person_id?:   number;
  start_date?:  string;
  salary?:      number;
  bonus?:       number;
  status?:      string;
  created_at?:  string;
  updated_at?:  string;
  person?: { id?: number; name?: string; full_name?: string; };
  job?:    { id?: number; title?: string; company?: { name?: string }; };
  company?: { name?: string; };
}

interface LoxoPlacementsResponse {
  placements?: LoxoPlacementSummary[];
  data?:       LoxoPlacementSummary[];
  results?:    LoxoPlacementSummary[];
  total?:      number;
  total_count?: number;
  scroll_id?:  string;
}

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

export async function GET(request: NextRequest) {
  const apiKey = process.env.LOXO_API_KEY;
  if (!apiKey) {
    return NextResponse.json({ error: 'LOXO_API_KEY not configured' }, { status: 500 });
  }

  const { searchParams } = request.nextUrl;

  // Only pass parameters the Loxo API actually accepts (no page/per_page/query)
  const params = new URLSearchParams();
  const scrollId = searchParams.get('scroll_id');
  if (scrollId) params.set('scroll_id', scrollId);
  const jobId = searchParams.get('job_id');
  if (jobId) params.set('job_id', jobId);

  // Lookback window — applied client-side after fetch (Loxo rejects date query params)
  const days    = Math.max(1, Math.min(365, Number(searchParams.get('days') || '30')));
  const sinceMs = Date.now() - days * 24 * 60 * 60 * 1000;

  // Minimum age — placements must be at least this old to show (default 7
  // days). Gives Loxo data a settling period: accidental stage moves get
  // reverted before the placement ever reaches the invoice portal.
  // Override with ?minAgeDays=0 to show brand-new placements too.
  const minAgeDays = Math.max(0, Math.min(365, Number(searchParams.get('minAgeDays') ?? '7')));
  const maxMs      = Date.now() - minAgeDays * 24 * 60 * 60 * 1000;

  try {
    const qs  = params.toString();
    const url = `${BASE}/placements${qs ? `?${qs}` : ''}`;

    const res = await fetch(url, {
      headers: { Authorization: `Bearer ${apiKey}`, Accept: 'application/json' },
      cache: 'no-store',
    });

    if (!res.ok) {
      const err = await res.text().catch(() => res.statusText);
      throw new Error(`Loxo placements list failed ${res.status}: ${err}`);
    }

    const raw: LoxoPlacementsResponse = await res.json();

    const rawList: LoxoPlacementSummary[] =
      raw.placements ?? raw.data ?? raw.results ?? [];

    // Filter to the window: within the lookback AND at least minAgeDays old.
    // Records with no created_at are always included so we don't silently drop anything
    const filtered = rawList.filter((p) => {
      if (!p.created_at) return true;
      const t = new Date(p.created_at).getTime();
      return t >= sinceMs && t <= maxMs;
    });

    // ── Verify each candidate is CURRENTLY hired on that job ────────
    // A placement record outlives accidental stage moves (e.g. someone
    // briefly moved to Hired, then back to Rejected) — without this
    // check, those wrong candidates show up as placed. Only placements
    // POSITIVELY identified as not-hired are excluded; if the stage
    // can't be determined the placement stays visible.
    const checks = await Promise.all(
      filtered.map((p) =>
        checkPlacementHired({
          id:        p.id,
          job_id:    p.job_id    ?? p.job?.id,
          person_id: p.person_id ?? p.person?.id,
        })
      )
    );
    const excluded: { id: number; name: string; detail: string }[] = [];
    const verified = filtered.filter((p, i) => {
      const check = checks[i];
      if (check.verdict === 'not_hired') {
        const name = p.person?.full_name ?? p.person?.name ?? '?';
        console.log(`[loxo/placements] excluding placement ${p.id} (${name}): not currently hired — ${check.detail}`);
        excluded.push({ id: p.id, name, detail: check.detail });
        return false;
      }
      if (check.verdict === 'unknown') {
        console.log(`[loxo/placements] placement ${p.id}: stage unknown (${check.detail}) — keeping`);
      }
      return true;
    });

    const placements = verified.map((p) => ({
      id:               p.id,
      jobId:            p.job_id    ?? p.job?.id,
      personId:         p.person_id ?? p.person?.id,
      candidateName:    p.person?.full_name ?? p.person?.name ?? '',
      institutionName:  p.job?.company?.name ?? p.company?.name ?? '',
      jobTitle:         p.job?.title ?? '',
      startDate:        p.start_date ?? '',
      salary:           p.salary ?? 0,
      status:           p.status ?? '',
      createdAt:        p.created_at ?? '',
    }));

    // Newest first
    placements.sort((a, b) =>
      new Date(b.createdAt || 0).getTime() - new Date(a.createdAt || 0).getTime()
    );

    return NextResponse.json({
      ok:       true,
      placements,
      total:    placements.length,
      hiddenCount: excluded.length,
      // /api/loxo/placements?debug=1 → see exactly who was excluded and why
      ...(searchParams.get('debug') ? { excluded } : {}),
      // Don't hand back a cursor for an empty page — it makes the UI
      // show a useless "Load more" button forever.
      scrollId: rawList.length > 0 ? (raw.scroll_id ?? null) : null,
    });

  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    console.error('[loxo/placements]', msg);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}