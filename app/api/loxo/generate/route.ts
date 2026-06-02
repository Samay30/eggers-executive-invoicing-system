// app/api/loxo/generate/route.ts
// Manual trigger: generate an invoice draft from any Loxo placement ID.
// Only accessible to authenticated approvers/submitters.
//
// GET  /api/loxo/generate?placementId=12345
// POST /api/loxo/generate   body: { placementId: 12345 }

import { NextRequest, NextResponse } from 'next/server';
import { getSession } from '@/lib/auth';
import { getPlacement, getJob, getPerson, getCompany } from '@/lib/loxo';
import { mapLoxoToInvoice } from '@/lib/loxoMapper';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

async function handle(placementId: number) {
  // Call 1: Placement
  const placement = await getPlacement(placementId);

  // Call 2: Job
  const job = await getJob(placement.job_id);

  // Calls 3 & 4 in parallel
  const [person, company] = await Promise.all([
    getPerson(placement.person_id),
    getCompany(job.company_id),
  ]);

  const invoiceData = mapLoxoToInvoice(placement, job, person, company);

  return {
    ok: true,
    placementId,
    invoiceData,
  };
}

export async function GET(request: NextRequest) {
  const session = getSession();
  if (!session) return NextResponse.json({ error: 'Not authenticated' }, { status: 401 });

  const placementId = Number(request.nextUrl.searchParams.get('placementId'));
  if (!placementId) return NextResponse.json({ error: 'placementId is required' }, { status: 400 });

  try {
    const result = await handle(placementId);
    return NextResponse.json(result);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    console.error('[loxo/generate] Error:', msg);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}

export async function POST(request: NextRequest) {
  const session = getSession();
  if (!session) return NextResponse.json({ error: 'Not authenticated' }, { status: 401 });

  let body: { placementId?: number };
  try {
    body = await request.json();
  } catch {
    return NextResponse.json({ error: 'Invalid JSON' }, { status: 400 });
  }

  const placementId = Number(body.placementId);
  if (!placementId) return NextResponse.json({ error: 'placementId is required' }, { status: 400 });

  try {
    const result = await handle(placementId);
    return NextResponse.json(result);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    console.error('[loxo/generate] Error:', msg);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}
