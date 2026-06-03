// app/api/loxo/placements/route.ts
// Lists recent placements from Loxo (last 7 days by default), filtered client-side.
// Uses cursor-based pagination (scroll_id) — page/per_page are NOT supported.
//
// GET /api/loxo/placements
// GET /api/loxo/placements?scroll_id=<cursor>   — next page
// GET /api/loxo/placements?days=14              — override lookback window (default 7)

import { NextRequest, NextResponse } from 'next/server';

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
  person?: {
    id?:        number;
    name?:      string;
    full_name?: string;
  };
  job?: {
    id?:     number;
    title?:  string;
    company?: { name?: string };
  };
  company?: { name?: string };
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

  // Only pass parameters the Loxo API actually accepts
  const params = new URLSearchParams();

  const scrollId = searchParams.get('scroll_id');
  if (scrollId) params.set('scroll_id', scrollId);

  const jobId = searchParams.get('job_id');
  if (jobId) params.set('job_id', jobId);

  // Days lookback for client-side filtering (not sent to Loxo)
  const days = Math.max(1, Math.min(90, Number(searchParams.get('days') || '7')));
  const sinceMs = Date.now() - days * 24 * 60 * 60 * 1000;

  try {
    const qs  = params.toString();
    const url = `${BASE}/placements${qs ? `?${qs}` : ''}`;

    const res = await fetch(url, {
      headers: {
        Authorization: `Bearer ${apiKey}`,
        Accept:        'application/json',
      },
      cache: 'no-store',
    });

    if (!res.ok) {
      const err = await res.text().catch(() => res.statusText);
      throw new Error(`Loxo placements list failed ${res.status}: ${err}`);
    }

    const raw: LoxoPlacementsResponse = await res.json();

    const rawList: LoxoPlacementSummary[] =
      raw.placements ?? raw.data ?? raw.results ?? [];

    // Filter client-side to the lookback window.
    // A placement with no created_at is always included so we never silently drop records.
    const filtered = rawList.filter((p) => {
      if (!p.created_at) return true;
      return new Date(p.created_at).getTime() >= sinceMs;
    });

    const placements = filtered.map((p) => ({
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

    placements.sort((a, b) =>
      new Date(b.createdAt || 0).getTime() - new Date(a.createdAt || 0).getTime()
    );

    return NextResponse.json({
      ok:       true,
      placements,
      total:    placements.length,
      // Return the scroll_id so the caller can fetch more pages if needed
      scrollId: raw.scroll_id ?? null,
    });

  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    console.error('[loxo/placements]', msg);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}