// app/api/loxo/historical/route.ts
// Read-only snapshot of every placement made in a given year (default 2026).
// Unlike /api/loxo/placements this does NOT apply the 30-day window, the
// minimum-age gate, or the hired-stage filter — it is a full historical
// list of what Loxo recorded for the year.
//
// Cursor-based pagination (scroll_id). page/per_page cause a 422 — not used.
//
//   GET /api/loxo/historical            → all placements created in 2026
//   GET /api/loxo/historical?year=2025  → override the year

import { NextRequest, NextResponse } from 'next/server';
import { getSession } from '@/lib/auth';

const AGENCY_SLUG = process.env.LOXO_AGENCY_SLUG ?? 'eggers-executive-search';
const BASE        = `https://pod4.app.loxo.co/api/${AGENCY_SLUG}`;

interface LoxoPlacementSummary {
  id:           number;
  job_id?:      number;
  person_id?:   number;
  start_date?:  string;
  salary?:      number;
  fee?:         number | string;
  status?:      string;
  created_at?:  string;
  person?: { id?: number; name?: string; full_name?: string };
  job?:    { id?: number; title?: string; company?: { name?: string } };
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

// Cap the number of pages we walk so a large history can't run forever.
const MAX_PAGES = 60;

function yearOf(p: LoxoPlacementSummary): number | null {
  const src = p.created_at || p.start_date || '';
  if (!src) return null;
  const d = new Date(src);
  return isNaN(d.getTime()) ? null : d.getFullYear();
}

export async function GET(request: NextRequest) {
  const session = getSession();
  if (!session) {
    return NextResponse.json({ error: 'Not authenticated.' }, { status: 401 });
  }

  const apiKey = process.env.LOXO_API_KEY;
  if (!apiKey) {
    return NextResponse.json({ error: 'LOXO_API_KEY not configured' }, { status: 500 });
  }

  const year = Math.max(2000, Math.min(2100, Number(request.nextUrl.searchParams.get('year')) || 2026));

  try {
    const collected: LoxoPlacementSummary[] = [];
    let scrollId: string | undefined;
    let total = 0;

    for (let page = 0; page < MAX_PAGES; page++) {
      const qs  = scrollId ? `?scroll_id=${encodeURIComponent(scrollId)}` : '';
      const url = `${BASE}/placements${qs}`;

      const res = await fetch(url, {
        headers: { Authorization: `Bearer ${apiKey}`, Accept: 'application/json' },
        cache: 'no-store',
      });
      if (!res.ok) {
        const err = await res.text().catch(() => res.statusText);
        throw new Error(`Loxo placements list failed ${res.status}: ${err}`);
      }

      const raw: LoxoPlacementsResponse = await res.json();
      const list = raw.placements ?? raw.data ?? raw.results ?? [];
      if (page === 0) total = raw.total ?? raw.total_count ?? 0;

      collected.push(...list);

      const next = raw.scroll_id;
      // Stop when the page is empty or the cursor stops advancing.
      if (list.length === 0 || !next || next === scrollId) break;
      scrollId = next;
    }

    const placements = collected
      .filter((p) => yearOf(p) === year)
      .map((p) => ({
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
      new Date(b.startDate || b.createdAt || 0).getTime() -
      new Date(a.startDate || a.createdAt || 0).getTime()
    );

    return NextResponse.json({
      ok:    true,
      year,
      placements,
      count: placements.length,
      scanned: collected.length,
      total,
    });

  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    console.error('[loxo/historical]', msg);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}