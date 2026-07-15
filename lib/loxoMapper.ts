// lib/loxoMapper.ts
// Maps raw Loxo API responses → PlacementInvoice
//
// After deploying, visit /api/loxo/fields to see your exact custom field slugs
// and update the SLUG_* constants below to match.

import { LoxoPlacement, LoxoJob, LoxoPerson, LoxoCompany, LoxoDynamicField, customField } from './loxo';
import { PlacementInvoice, emptyInvoice, ContractType, FeeBasis, FeeType } from './types';

// ── UPDATE THESE after visiting /api/loxo/fields ─────────────────────
const SLUG_CONTRACT_TYPE        = 'contract_type';
const SLUG_FEE_PERCENTAGE       = 'fee_percentage';
const SLUG_FEE_TYPE             = 'fee_type';
const SLUG_FEE_BASIS            = 'fee_basis';
const SLUG_OUT_OF_BUILDING_DATE = 'out_of_building_date';
const SLUG_FIRST_TIME_CLIENT    = 'first_time_client';
// ─────────────────────────────────────────────────────────────────────

export function mapLoxoToInvoice(
  placement: LoxoPlacement,
  job:       LoxoJob,
  person:    LoxoPerson,
  company:   LoxoCompany
): Partial<PlacementInvoice> {
  const inv = emptyInvoice();
  const df  = placement.dynamic_fields;

  // Recruiters — from job.job_owners. When the placement has no job (or the
  // job carries no owners) fall back to owner/split data on the placement
  // itself, which is where Loxo records the split owners.
  const pAny = placement as unknown as Record<string, any>;
  // placement.person.name / placement.job.company.name are always present
  // on the placement record itself (unlike the separate getPerson/getJob/
  // getCompany detail calls, which can fail or come back thin) — used below
  // as guaranteed fallbacks for candidate name and institution name.
  const placementAny = placement as unknown as { person?: { name?: string }; job?: { company?: { name?: string } } };
  let recruiterSource: any[] = (job.job_owners ?? []) as any[];
  if (recruiterSource.length === 0) {
    const splitOwners = (pAny.splits ?? pAny.owners ?? pAny.recruiters ?? [])
      .map((s: any) => s?.owner ?? s?.user ?? s)
      .filter(Boolean);
    if (splitOwners.length > 0) recruiterSource = splitOwners;
  }
  inv.recruiters = recruiterSource.slice(0, 3).map((u: any) => ({
    name:  u?.name ?? [u?.first_name, u?.last_name].filter(Boolean).join(' ') ?? '',
    email: u?.email ?? '',
  })).filter((r: { name: string; email: string }) => r.name || r.email);

  // Client / bank
  // company.name comes from the separate getCompany() detail call, which
  // depends on job.company_id resolving correctly. placement.job.company.name
  // is always present on the placement record itself — use it as a
  // guaranteed fallback.
  inv.institutionName = company.name ?? placementAny.job?.company?.name ?? '';
  inv.bankHoldingName = company.parent_company_name ?? '';

  const addr = company.company_addresses?.[0];
  inv.headquarters = {
    mailingAddress: addr?.address_1 ?? '',
    cityStateZip:   addr ? `${addr.city ?? ''}, ${addr.state ?? ''} ${addr.zip ?? ''}`.trim() : '',
    phone:          company.company_phones?.[0]?.number ?? '',
  };

  inv.firstTimeClient =
    placement.first_time_client ??
    (customField<boolean>(df, SLUG_FIRST_TIME_CLIENT, false) as boolean);

  // AP contact — find billing/AP person in company_people
  const apPerson = findApContact(company.company_people ?? []);
  inv.apContact = {
    name:     apPerson?.name     ?? '',
    location: apPerson?.location ?? '',
    email:    apPerson?.email    ?? '',
    phone:    apPerson?.phone    ?? '',
  };

  // Hiring officials — NOT emailed, just stored for reference
  inv.hiringOfficials = (job.job_contacts ?? []).slice(0, 5).map((c) => ({
    name:     c.name  ?? '',
    position: c.title ?? '',
    email:    c.email ?? '',
    phone:    c.phone ?? '',
  }));

  // Candidate
  // person.full_name / first_name+last_name come from the separate
  // getPerson() detail call, which can fail or come back thin. The
  // placement record itself always carries person.name — use it as a
  // guaranteed fallback so the name never silently drops to blank.
  inv.candidateFullName =
    person.full_name ??
    (`${person.first_name ?? ''} ${person.last_name ?? ''}`.trim() || undefined) ??
    placementAny.person?.name ??
    '';

  const personAny = person as unknown as Record<string, any>;
  const prevProfile = (person.person_job_profiles ?? []).find((p) => !p.current)
    ?? person.person_job_profiles?.[0];
  inv.previousInstitution =
    firstStr(prevProfile?.company_name, personAny.company_name, personAny.current_company);
  inv.previousPosition =
    firstStr(prevProfile?.title, personAny.title, personAny.current_title);

  inv.officialStartDate = toIso(placement.start_date) ?? '';
  inv.outOfBuildingDate =
    toIso(placement.out_of_building_date) ??
    toIso(customField<string>(df, SLUG_OUT_OF_BUILDING_DATE, '')) ??
    '';

  const jobAny     = job as unknown as Record<string, any>;
  const companyAny = company as unknown as Record<string, any>;
  // Structured "City, State" built from discrete city/state fields (job's own
  // if Loxo returns them, otherwise the company/bank HQ's). This is the value
  // that reliably carries a state — job.location and location_name are free
  // text on the Loxo side and very often come back as just a city or market
  // name ("Omaha") with no state at all.
  const cityState  = [jobAny.city ?? companyAny.city, jobAny.state ?? companyAny.state]
    .filter(Boolean).join(', ');
  inv.newPosition            = firstStr(job.title, jobAny.name);
  // Prefer the structured cityState first so State reliably makes it through
  // to the invoice/master tracker; only fall back to the free-text location
  // fields when neither job nor company has discrete city/state data.
  inv.bankLocationMarket     = firstStr(cityState, job.location, jobAny.location_name);
  inv.specificBranchLocation = firstStr(job.office_location, jobAny.office);
  inv.notes                  = firstStr(placement.notes);

  // Compensation
  const contractTypeRaw = customField<string>(df, SLUG_CONTRACT_TYPE, '').toLowerCase();
  let contractType: ContractType = '';
  if (contractTypeRaw.includes('contingent'))  contractType = 'contingent';
  else if (contractTypeRaw.includes('retain')) contractType = 'retained';
  // Default: if the contract_type custom field isn't set in Loxo, treat
  // the placement as contingent so the salary × fee% math can run.
  // (The approver can still adjust before sending.)
  if (!contractType) contractType = 'contingent';
  inv.contractType = contractType;

  // Fee — the Loxo placement form has a Fee value + a Fee type (Percentage /
  // Flat / Hourly). resolveFee normalises tenant-specific formats into a fee
  // type plus the relevant value(s).
  const fee        = resolveFee(placement, job, df);
  const feeType    = fee.feeType;
  const feePct     = fee.percent;     // contract fee % (percentage fees)
  const flatFee    = fee.flat;        // flat invoice amount (flat fees)
  const hourlyRate = fee.hourlyRate;  // $/hour (hourly fees)

  // Hours (hourly only) — Loxo often doesn't store this on the placement, so
  // it may be 0 and the approver fills it in. Pull it defensively if present.
  const hoursTok = parseFeeToken(
    findDynamicFee(df, 'hours') ?? (placement as unknown as Record<string, unknown>).hours,
  );
  const hours = Number.isFinite(hoursTok.value) && hoursTok.value > 0 ? hoursTok.value : 0;

  const feeBasisRaw = customField<string>(df, SLUG_FEE_BASIS, '').toLowerCase();
  const feeBasis: FeeBasis =
    feeBasisRaw.includes('bonus') ? 'base_plus_bonus'
    : feeBasisRaw.includes('base') ? 'base_only'
    : '';

  // Loxo returns salary/bonus as strings ("250000.0"), so coerce to real
  // numbers — otherwise the math works (JS coerces in ×) but formatCurrency
  // sees a string, Number.isFinite is false, and it renders $0.
  const baseSalary = Number(placement.salary) || 0;
  const year1Bonus = Number(placement.bonus)  || 0;
  const totalComp  = feeBasis === 'base_plus_bonus' ? baseSalary + year1Bonus : baseSalary;

  let invoiceAmt: number;
  if (feeType === 'flat')        invoiceAmt = flatFee;
  else if (feeType === 'hourly') invoiceAmt = hourlyRate * hours;
  else                           invoiceAmt = totalComp * (feePct / 100);

  inv.contingent = {
    feeBasis,
    feeType,
    contractFeePercent: feePct,
    baseSalary,
    year1Bonus,
    totalCompensation:  totalComp,
    flatAmount:  feeType === 'flat'   ? flatFee    : undefined,
    hourlyRate:  feeType === 'hourly' ? hourlyRate : undefined,
    hours:       feeType === 'hourly' ? hours      : undefined,
    invoiceAmount:      Math.round(invoiceAmt * 100) / 100,
  };

  return inv;
}

// ── Fee resolution ───────────────────────────────────────────────────
// Loxo tenants differ in how the placement Fee is stored: a native field,
// a dynamic/custom field, a number, or a formatted string ("25%", "$25,000").
// resolveFee normalises all of that into either a percentage or a flat amount.

interface ResolvedFee { feeType: FeeType; percent: number; flat: number; hourlyRate: number; }

// Parse a fee value that may be a number or a string with %, $, or commas.
function parseFeeToken(raw: unknown): { value: number; hadPercent: boolean; hadDollar: boolean } {
  if (raw == null) return { value: NaN, hadPercent: false, hadDollar: false };
  if (typeof raw === 'number') return { value: raw, hadPercent: false, hadDollar: false };
  const s = String(raw);
  const hadPercent = s.includes('%');
  const hadDollar  = /\$|usd|dollar/i.test(s);
  const cleaned = s.replace(/[^0-9.\-]/g, '');     // strip %, $, commas, spaces, text
  const value = cleaned === '' ? NaN : Number(cleaned);
  return { value, hadPercent, hadDollar };
}

// Find a dynamic/custom field whose slug or name contains ALL the given
// keywords (case-insensitive). Returns its raw value, or undefined.
function findDynamicFee(fields: LoxoDynamicField[] | undefined, ...needles: string[]): unknown {
  if (!fields?.length) return undefined;
  const f = fields.find((x) => {
    const key = `${x.slug ?? ''} ${x.name ?? ''}`.toLowerCase();
    return needles.every((n) => key.includes(n));
  });
  return f?.value;
}

function resolveFee(
  placement: LoxoPlacement,
  job: LoxoJob,
  df: LoxoDynamicField[] | undefined,
): ResolvedFee {
  // Explicit fee-type hint from any available source ('' falls through).
  const feeTypeRaw = String(
    placement.fee_type ||
    job.fee_type ||
    customField<string>(df, SLUG_FEE_TYPE, '') ||
    (findDynamicFee(df, 'fee', 'type') ?? '')
  ).toLowerCase();
  const typeSaysHourly  = /hour|hourly|\bhr\b|\/hr|per hour/.test(feeTypeRaw);
  const typeSaysFlat    = /flat|fixed|amount|dollar|\$|usd|retain/.test(feeTypeRaw);
  const typeSaysPercent = /percent|%|pct/.test(feeTypeRaw);

  // Candidate fee values, most specific first.
  const pAny = placement as unknown as Record<string, unknown>;
  const jAny = job as unknown as Record<string, unknown>;
  const candidates: unknown[] = [
    customField<unknown>(df, SLUG_FEE_PERCENTAGE, undefined),
    findDynamicFee(df, 'fee', 'percent'),
    findDynamicFee(df, 'fee', 'rate'),
    findDynamicFee(df, 'fee'),                       // any field mentioning "fee"
    pAny.fee_percentage,
    pAny.fee,
    pAny.fee_amount,
    pAny.fee_rate,
    jAny.fee_percentage,
    jAny.fee,
  ];

  let chosen = { value: NaN, hadPercent: false, hadDollar: false };
  for (const c of candidates) {
    const t = parseFeeToken(c);
    if (Number.isFinite(t.value) && t.value > 0) { chosen = t; break; }
  }
  if (!Number.isFinite(chosen.value) || chosen.value <= 0) {
    return { feeType: 'percentage', percent: 0, flat: 0, hourlyRate: 0 };
  }

  // Decide the fee type:
  // explicit hourly → explicit flat/percent → symbol on the value → magnitude.
  // Hourly MUST come from the explicit type — an hourly rate like 75 would
  // otherwise be misread as 75% by the magnitude heuristic.
  let feeType: FeeType;
  if (typeSaysHourly)                              feeType = 'hourly';
  else if (typeSaysFlat && !typeSaysPercent)       feeType = 'flat';
  else if (typeSaysPercent && !typeSaysFlat)       feeType = 'percentage';
  else if (chosen.hadDollar && !chosen.hadPercent) feeType = 'flat';
  else if (chosen.hadPercent)                      feeType = 'percentage';
  else                                             feeType = chosen.value > 100 ? 'flat' : 'percentage';

  if (feeType === 'hourly') {
    return { feeType, percent: 0, flat: 0, hourlyRate: Math.round(chosen.value * 100) / 100 };
  }
  if (feeType === 'flat') {
    return { feeType, percent: 0, flat: Math.round(chosen.value * 100) / 100, hourlyRate: 0 };
  }
  // Percentage. A fraction like 0.25 means 25%.
  let pct = chosen.value;
  if (pct > 0 && pct <= 1) pct = Math.round(pct * 10000) / 100;
  return { feeType, percent: pct, flat: 0, hourlyRate: 0 };
}

// First non-empty, trimmed string from the candidates (treats '' as missing
// so fallback chains work even when Loxo returns empty strings).
function firstStr(...vals: unknown[]): string {
  for (const v of vals) {
    if (v != null) {
      const s = String(v).trim();
      if (s) return s;
    }
  }
  return '';
}

function findApContact(people: NonNullable<LoxoCompany['company_people']>[number][]) {
  return (
    people.find((p) => /billing|payable|^ap\b/i.test(p.title ?? '')) ??
    people[0]
  );
}

function toIso(s?: string): string | undefined {
  if (!s) return undefined;
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const d = new Date(s);
  if (!isNaN(d.getTime())) return d.toISOString().split('T')[0];
  return undefined;
}