// app/api/loxo/inspect/route.ts
// DIAGNOSTIC endpoint — shows exactly why each placement is kept or
// excluded by the hired-stage check, plus the raw data the decision is
// based on. Use this when the sidebar shows wrong candidates (or hides
// right ones) to see what YOUR Loxo tenant actually calls its stages.
//
//   GET /api/loxo/inspect                     → verdict summary for recent placements
//   GET /api/loxo/inspect?placementId=12345   → deep dump for one placement
//
// Requires being logged in. Open the URL in the same browser where
// you're logged into the portal, e.g.:
//   http://localhost:3000/api/loxo/inspect

import { NextRequest, NextResponse } from 'next/server';
import { getSession } from '@/lib/auth';
import {
  getPlacement,
  getJobCandidates,
  getStageDictionaries,
  assessCandidacy,
  checkPlacementHired,
} from '@/lib/loxo';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

const AGENCY_SLUG = process.env.LOXO_AGENCY_SLUG ?? 'eggers-executive-search';
const BASE        = `https://pod4.app.loxo.co/api/${AGENCY_SLUG}`;

export async function GET(request: NextRequest) {
  if (!getSession()) {
    return NextResponse.json({ error: 'Not authenticated — log into the portal first, then open this URL in the same browser.' }, { status: 401 });
  }
  if (!process.env.LOXO_API_KEY) {
    return NextResponse.json({ error: 'LOXO_API_KEY not configured' }, { status: 500 });
  }

  const placementIdParam = request.nextUrl.searchParams.get('placementId');

  try {
    const dict = await getStageDictionaries();
    const dictInfo = {
      workflowStages: Object.fromEntries(dict.workflow),
      activityTypes:  Object.fromEntries(dict.activity),
    };

    // ── Deep dump for one placement ─────────────────────────────────
    if (placementIdParam) {
      const placementId = Number(placementIdParam);
      const placement   = await getPlacement(placementId);
      const jobId    = placement.job_id;
      const personId = placement.person_id;

      let candidacies: Record<string, unknown>[] = [];
      let totalCandidatesOnJob = 0;
      if (jobId) {
        const all = await getJobCandidates(jobId);
        totalCandidatesOnJob = all.length;
        candidacies = all.filter((c) => {
          if (Number(c.person_id) === personId) return true;
          const person = c.person as Record<string, unknown> | undefined;
          return !!person && Number(person.id) === personId;
        });
      }

      const check = await checkPlacementHired({ id: placementId, job_id: jobId, person_id: personId });

      return NextResponse.json({
        ok: true,
        placement,
        totalCandidatesOnJob,
        matchedCandidacies: candidacies,
        assessments: candidacies.map((c) => assessCandidacy(c, dict)),
        finalVerdict: check,
        stageDictionaries: dictInfo,
      });
    }

    // ── Summary for recent placements ───────────────────────────────
    const res = await fetch(`${BASE}/placements`, {
      headers: { Authorization: `Bearer ${process.env.LOXO_API_KEY}`, Accept: 'application/json' },
      cache: 'no-store',
    });
    if (!res.ok) throw new Error(`Loxo placements list failed ${res.status}`);
    const raw = await res.json();
    const list: Record<string, unknown>[] = raw.placements ?? raw.data ?? raw.results ?? [];

    const rows = await Promise.all(list.map(async (p) => {
      const id       = Number(p.id);
      const jobId    = Number(p.job_id ?? (p.job as Record<string, unknown> | undefined)?.id) || undefined;
      const personId = Number(p.person_id ?? (p.person as Record<string, unknown> | undefined)?.id) || undefined;
      const check    = await checkPlacementHired({ id, job_id: jobId, person_id: personId });
      const person   = p.person as Record<string, unknown> | undefined;
      return {
        placementId:   id,
        candidateName: person?.full_name ?? person?.name ?? '',
        jobId, personId,
        verdict: check.verdict,
        detail:  check.detail,
        deepDumpUrl: `/api/loxo/inspect?placementId=${id}`,
      };
    }));

    return NextResponse.json({
      ok: true,
      note: 'verdict=not_hired → hidden from sidebar; hired/unknown → shown. Open deepDumpUrl for full raw data on any row.',
      placements: rows,
      stageDictionaries: dictInfo,
    });

  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    console.error('[loxo/inspect]', msg);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}