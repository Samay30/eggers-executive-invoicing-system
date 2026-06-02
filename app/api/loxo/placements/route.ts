// app/api/loxo/placements/route.ts
// Lists all placements from Loxo — fast single call, no detail fetching.
// The sidebar uses this to show all historical placements immediately.
// Full invoice data is only fetched when a recruiter clicks one (via /api/loxo/generate).
//
// GET /api/loxo/placements?page=1&per_page=50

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
  page?:       number;
  per_page?:   number;
}

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

export async function GET(request: NextRequest) {
  const apiKey = process.env.LOXO_API_KEY;
  if (!apiKey) {
    return NextResponse.json({ error: 'LOXO_API_KEY not configured' }, { status: 500 });
  }

  const { searchParams } = request.nextUrl;
  const page     = searchParams.get('page')     || '1';
  const per_page = searchParams.get('per_page') || '50';

  try {
    const url = `${BASE}/placements?page=${page}&per_page=${per_page}`;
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
      total:   raw.total ?? raw.total_count ?? placements.length,
      page:    Number(page),
      perPage: Number(per_page),
    });

  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    console.error('[loxo/placements]', msg);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}