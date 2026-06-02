// app/api/loxo/generate/route.ts
// Manual trigger: GET /api/loxo/generate?placementId=12345

import { NextRequest, NextResponse } from 'next/server';
import { getPlacement, getJob, getPerson, getCompany } from '@/lib/loxo';
import { mapLoxoToInvoice } from '@/lib/loxoMapper';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

export async function GET(request: NextRequest) {
  const placementId = Number(request.nextUrl.searchParams.get('placementId'));
  if (!placementId) return NextResponse.json({ error: 'placementId is required' }, { status: 400 });

  try {
    const placement = await getPlacement(placementId);
    const job       = await getJob(placement.job_id);
    const [person, company] = await Promise.all([
      getPerson(placement.person_id),
      getCompany(job.company_id),
    ]);
    const invoiceData = mapLoxoToInvoice(placement, job, person, company);
    return NextResponse.json({ ok: true, placementId, invoiceData });
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}