// app/api/loxo/generate/route.ts
// GET /api/loxo/generate?placementId=12345
//
// Fetches all Loxo records and maps to PlacementInvoice.
// Accepts hint_* params as fallbacks when API fields are missing
// (e.g. when job_id is absent, hint_institution fills institutionName).

import { NextRequest, NextResponse } from 'next/server';
import { mapLoxoToInvoice } from '@/lib/loxoMapper';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

const AGENCY_SLUG = process.env.LOXO_AGENCY_SLUG ?? 'eggers-executive-search';
const BASE        = `https://pod4.app.loxo.co/api/${AGENCY_SLUG}`;

async function loxoFetch(path: string) {
  const apiKey = process.env.LOXO_API_KEY!;
  const res = await fetch(`${BASE}/${path}`, {
    headers: { Authorization: `Bearer ${apiKey}`, Accept: 'application/json' },
    cache: 'no-store',
  });
  if (!res.ok) {
    const err = await res.text().catch(() => res.statusText);
    throw new Error(`Loxo GET /${path} → ${res.status}: ${err}`);
  }
  return res.json();
}

export async function GET(request: NextRequest) {
  const sp = request.nextUrl.searchParams;
  const placementId = Number(sp.get('placementId'));
  if (!placementId) return NextResponse.json({ error: 'placementId is required' }, { status: 400 });

  const apiKey = process.env.LOXO_API_KEY;
  if (!apiKey) return NextResponse.json({ error: 'LOXO_API_KEY not configured' }, { status: 500 });

  // Hint params — pre-filled from the placements list summary, used as fallbacks
  const hints = {
    institution:   sp.get('hint_institution')  ?? '',
    candidateName: sp.get('hint_candidate')    ?? '',
    jobTitle:      sp.get('hint_job_title')    ?? '',
    startDate:     sp.get('hint_start_date')   ?? '',
  };

  try {
    // 1. Fetch raw placement
    const rawPlacement = await loxoFetch(`placements/${placementId}`);
    console.log('[loxo/generate] raw placement:', JSON.stringify(rawPlacement, null, 2));

    // Loxo may wrap: { placement: {...} } or return object directly
    const p = rawPlacement?.placement ?? rawPlacement;

    const jobId    = p.job_id    ?? p.job?.id    ?? null;
    const personId = p.person_id ?? p.person?.id ?? null;

    // 2. Fetch job
    const rawJob = jobId
      ? await loxoFetch(`jobs/${jobId}`).catch((err: Error) => {
          console.warn(`[loxo/generate] getJob(${jobId}) failed:`, err.message);
          return null;
        })
      : null;
    console.log('[loxo/generate] raw job:', JSON.stringify(rawJob, null, 2));

    const job       = rawJob?.job ?? rawJob;
    const companyId = job?.company_id ?? null;

    // 3. Fetch person + company in parallel
    const [rawPerson, rawCompany] = await Promise.all([
      personId
        ? loxoFetch(`people/${personId}`).catch((err: Error) => {
            console.warn(`[loxo/generate] getPerson(${personId}) failed:`, err.message);
            return null;
          })
        : Promise.resolve(null),
      companyId
        ? loxoFetch(`companies/${companyId}`).catch((err: Error) => {
            console.warn(`[loxo/generate] getCompany(${companyId}) failed:`, err.message);
            return null;
          })
        : Promise.resolve(null),
    ]);
    console.log('[loxo/generate] raw person:', JSON.stringify(rawPerson, null, 2));
    console.log('[loxo/generate] raw company:', JSON.stringify(rawCompany, null, 2));

    const person  = rawPerson?.person   ?? rawPerson  ?? {};
    const company = rawCompany?.company ?? rawCompany ?? {};

    // 4. Normalize — spread the raw record first so NO native field is lost,
    // then layer hint fallbacks and safe defaults on top. Hand-picking only
    // a few fields (the old approach) is what left most parameters unmapped.
    const normalizedPlacement = {
      ...p,
      id:                   p.id             ?? placementId,
      job_id:               jobId            ?? 0,
      person_id:            personId         ?? 0,
      start_date:           p.start_date     ?? p.started_at ?? hints.startDate ?? '',
      end_date:             p.end_date       ?? p.ended_at ?? '',
      salary:               p.salary         ?? p.base_salary ?? 0,
      bonus:                p.bonus          ?? p.year1_bonus ?? 0,
      // Fee — the placement form's Fee value + Fee type. Pulled through so
      // the mapper can turn it into the contract fee % / invoice amount.
      fee:                  p.fee            ?? p.fee_amount ?? 0,
      fee_type:             p.fee_type       ?? p.feeType ?? '',
      fee_percentage:       p.fee_percentage ?? p.feePercentage ?? undefined,
      currency:             p.currency       ?? p.salary_currency ?? '',
      placement_type:       p.placement_type ?? p.employment_type ?? p.type ?? '',
      notes:                p.notes          ?? p.note ?? '',
      dynamic_fields:       p.dynamic_fields ?? p.custom_fields ?? [],
      out_of_building_date: p.out_of_building_date ?? '',
      first_time_client:    p.first_time_client ?? false,
    };

    const normalizedJob = {
      ...(job ?? {}),
      id:              job?.id              ?? 0,
      title:           job?.title           ?? job?.name ?? hints.jobTitle,
      location:        job?.location        ?? job?.city ?? '',
      office_location: job?.office_location ?? '',
      company_id:      job?.company_id      ?? 0,
      job_owners:      job?.job_owners      ?? job?.owners    ?? [],
      job_contacts:    job?.job_contacts    ?? job?.contacts  ?? [],
      // Job-level fee fields are a fallback when the placement has none.
      fee:             job?.fee             ?? undefined,
      fee_type:        job?.fee_type        ?? '',
      fee_percentage:  job?.fee_percentage  ?? undefined,
    };

    const normalizedPerson = {
      ...(person ?? {}),
      id:                  person?.id         ?? 0,
      full_name:           person?.full_name   ?? person?.name
                           ?? (person?.first_name || person?.last_name
                               ? `${person?.first_name ?? ''} ${person?.last_name ?? ''}`.trim()
                               : hints.candidateName),
      first_name:          person?.first_name  ?? '',
      last_name:           person?.last_name   ?? '',
      emails:              person?.emails      ?? (person?.email ? [{ email: person.email }] : []),
      phones:              person?.phones      ?? (person?.phone ? [{ phone: person.phone }] : []),
      person_job_profiles: person?.person_job_profiles ?? person?.job_profiles ?? [],
    };

    const normalizedCompany = {
      ...(company ?? {}),
      id:                  company?.id                  ?? 0,
      // Use hint_institution when company fetch failed (job_id missing or 404)
      name:                company?.name                ?? hints.institution,
      parent_company_name: company?.parent_company_name ?? company?.parent_name ?? '',
      company_addresses:   company?.company_addresses   ?? company?.addresses   ?? [],
      company_phones:      company?.company_phones      ?? company?.phones      ?? [],
      company_emails:      company?.company_emails      ?? company?.emails      ?? [],
      company_people:      company?.company_people      ?? company?.people      ?? [],
    };

    const invoiceData = mapLoxoToInvoice(
      normalizedPlacement,
      normalizedJob,
      normalizedPerson,
      normalizedCompany,
    );

    return NextResponse.json({
      ok: true,
      placementId,
      invoiceData,
      _raw: { placement: rawPlacement, job: rawJob, person: rawPerson, company: rawCompany },
    });

  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    console.error('[loxo/generate] failed:', msg);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}