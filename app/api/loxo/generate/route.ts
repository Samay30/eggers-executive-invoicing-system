// app/api/loxo/generate/route.ts
// Manual trigger: GET /api/loxo/generate?placementId=12345
//
// Fetches all Loxo records for a placement and maps them to a PlacementInvoice.
// Handles missing job_id gracefully — job data is treated as optional.

import { NextRequest, NextResponse } from 'next/server';
import { getPlacement, getJob, getPerson, getCompany } from '@/lib/loxo';
import { mapLoxoToInvoice } from '@/lib/loxoMapper';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

export async function GET(request: NextRequest) {
  const placementId = Number(request.nextUrl.searchParams.get('placementId'));
  if (!placementId) return NextResponse.json({ error: 'placementId is required' }, { status: 400 });

  try {
    // Fetch the placement detail
    const placement = await getPlacement(placementId);

    // job_id can be missing from the Loxo response — guard before calling getJob
    const jobId = placement.job_id;
    if (!jobId) {
      console.warn(`[loxo/generate] placement ${placementId} has no job_id — skipping job/company fetch`);
    }

    // Fetch job (and derive company_id from it) only when job_id is present
    const job = jobId ? await getJob(jobId).catch((err) => {
      console.warn(`[loxo/generate] getJob(${jobId}) failed: ${err.message} — continuing without job data`);
      return null;
    }) : null;

    const companyId = job?.company_id;

    // Fetch person and company in parallel; both are optional if IDs are missing
    const [person, company] = await Promise.all([
      placement.person_id
        ? getPerson(placement.person_id).catch((err) => {
            console.warn(`[loxo/generate] getPerson failed: ${err.message}`);
            return null;
          })
        : Promise.resolve(null),
      companyId
        ? getCompany(companyId).catch((err) => {
            console.warn(`[loxo/generate] getCompany failed: ${err.message}`);
            return null;
          })
        : Promise.resolve(null),
    ]);

    // mapLoxoToInvoice now receives null-safe values
    const invoiceData = mapLoxoToInvoice(
      placement,
      job   ?? { id: 0, company_id: 0 },
      person  ?? { id: 0 },
      company ?? { id: 0 },
    );

    return NextResponse.json({ ok: true, placementId, invoiceData });
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    console.error('[loxo/generate] failed:', msg);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}