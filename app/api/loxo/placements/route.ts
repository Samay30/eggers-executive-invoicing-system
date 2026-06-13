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

  // Minimum age — placements must be at least this old to show (default 0
  // = real time). Override with ?minAgeDays=N to add a settling period so
  // accidental stage moves get reverted before reaching the portal.
  const minAgeDays = Math.max(0, Math.min(365, Number(searchParams.get('minAgeDays') ?? '0')));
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

    // ── Annotate each candidate with its CURRENT hired status ───────
    // A placement record outlives accidental/ reverted stage moves (someone
    // briefly moved to Hired then back to Rejected leaves the record behind).
    // We DON'T drop those here anymore — dropping them is exactly why a
    // freshly-made placement could fail to show up. Instead we tag every
    // placement with hiredStatus so the UI can surface a "this candidate is
    // no longer hired — the invoice may not be needed" notice and move it to
    // Deleted, while brand-new placements appear instantly.
    //
    // Opt back into the old hide-on-not-hired behaviour with ?filterHired=1.
    const filterHired = searchParams.get('filterHired') === '1';

    const checks = await Promise.all(
      filtered.map((p) =>
        checkPlacementHired({
          id:        p.id,
          job_id:    p.job_id    ?? p.job?.id,
          person_id: p.person_id ?? p.person?.id,
        })
      )
    );

    const annotated = filtered.map((p, i) => ({ p, check: checks[i] }));
    const notHiredCount = annotated.filter((a) => a.check.verdict === 'not_hired').length;

    // When filterHired is on, drop not-hired placements (legacy behaviour).
    const kept = filterHired
      ? annotated.filter((a) => a.check.verdict !== 'not_hired')
      : annotated;

    const placements = kept.map(({ p, check }) => ({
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
      // 'hired' | 'not_hired' | 'unknown' — drives the UI removal notice
      hiredStatus:      check.verdict,
      hiredDetail:      check.detail,
    }));

    // Newest first
    placements.sort((a, b) =>
      new Date(b.createdAt || 0).getTime() - new Date(a.createdAt || 0).getTime()
    );

    return NextResponse.json({
      ok:       true,
      placements,
      total:    placements.length,
      // How many in this page are no longer hired (informational only —
      // they're still returned above unless ?filterHired=1).
      hiddenCount: notHiredCount,
      // /api/loxo/placements?debug=1 → see the not-hired ones and why
      ...(searchParams.get('debug')
        ? { notHired: placements.filter((p) => p.hiredStatus === 'not_hired') }
        : {}),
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