// app/api/loxo/placements/route.ts
// Lists all placements from Loxo using cursor-based pagination (scroll_id).
// The Loxo placements endpoint does NOT support page/per_page parameters.
// Use scroll_id returned in each response to fetch the next page.
//
// GET /api/loxo/placements
// GET /api/loxo/placements?scroll_id=<cursor>   — next page
// GET /api/loxo/placements?job_id=<id>          — filter by job
// GET /api/loxo/placements?query=<lucene>       — search

import { NextRequest, NextResponse } from 'next/server';

const AGENCY_SLUG = process.env.LOXO_AGENCY_SLUG ?? 'eggers-executive-search';
const BASE        = `https://pod4.app.loxo.co/api/${AGENCY_SLUG}`;

// Shape returned by Loxo's placements list endpoint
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
  // Loxo often embeds basic person/job info in the list response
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
  // Cursor for the next page — pass back as scroll_id to get more results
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

  // Build Loxo query params — only the parameters the API actually accepts
  const params = new URLSearchParams();

  // Cursor-based pagination: pass scroll_id to get the next page of results
  const scrollId = searchParams.get('scroll_id');
  if (scrollId) params.set('scroll_id', scrollId);

  // Optional filters supported by the Loxo placements endpoint
  const jobId  = searchParams.get('job_id');
  if (jobId)  params.set('job_id', jobId);

  const query  = searchParams.get('query');
  if (query)  params.set('query', query);

  const includeRelated = searchParams.get('include_related_agencies');
  if (includeRelated) params.set('include_related_agencies', includeRelated);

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

    // Loxo can return the array under different keys — handle all of them
    const rawList: LoxoPlacementSummary[] =
      raw.placements ?? raw.data ?? raw.results ?? [];

    // Normalise into a consistent shape for the UI
    const placements = rawList.map((p) => ({
      id:               p.id,
      jobId:            p.job_id   ?? p.job?.id,
      personId:         p.person_id ?? p.person?.id,
      candidateName:    p.person?.full_name ?? p.person?.name ?? '',
      institutionName:  p.job?.company?.name ?? p.company?.name ?? '',
      jobTitle:         p.job?.title ?? '',
      startDate:        p.start_date ?? '',
      salary:           p.salary ?? 0,
      status:           p.status ?? '',
      createdAt:        p.created_at ?? '',
    }));

    // Sort newest first
    placements.sort((a, b) =>
      new Date(b.createdAt || 0).getTime() - new Date(a.createdAt || 0).getTime()
    );

    return NextResponse.json({
      ok: true,
      placements,
      total:    raw.total ?? raw.total_count ?? placements.length,
      // Return the scroll_id so the caller can fetch the next page
      scrollId: raw.scroll_id ?? null,
    });

  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    console.error('[loxo/placements]', msg);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}