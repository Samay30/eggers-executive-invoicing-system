// lib/loxoMapper.ts
// Maps raw Loxo API responses → PlacementInvoice
//
// After deploying, visit /api/loxo/fields to see your exact custom field slugs
// and update the SLUG_* constants below to match.

import { LoxoPlacement, LoxoJob, LoxoPerson, LoxoCompany, customField } from './loxo';
import { PlacementInvoice, emptyInvoice, ContractType, FeeBasis } from './types';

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
  inv.institutionName = company.name ?? '';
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
  inv.candidateFullName =
    person.full_name ??
    `${person.first_name ?? ''} ${person.last_name ?? ''}`.trim();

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
  const cityState  = [jobAny.city ?? companyAny.city, jobAny.state ?? companyAny.state]
    .filter(Boolean).join(', ');
  inv.newPosition            = firstStr(job.title, jobAny.name);
  inv.bankLocationMarket     = firstStr(job.location, jobAny.location_name, cityState);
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

  // Fee — read straight off the Loxo placement. The placement form has a
  // Fee value plus a Fee type ("Percentage" or a flat dollar amount), so
  // fee_type decides how the number is interpreted:
  //   Percentage → it is the contract fee %, invoice = total comp × fee%
  //   Flat/Fixed → it is the invoice dollar amount directly
  // Custom field first, then the native placement field, then the job.
  const feeTypeRaw = String(
    placement.fee_type ??
    job.fee_type ??
    customField<string>(df, SLUG_FEE_TYPE, '')
  ).toLowerCase();
  const feeIsFlat = /flat|fixed|amount|dollar|\$|usd/.test(feeTypeRaw);

  const rawFee =
    Number(customField(df, SLUG_FEE_PERCENTAGE, 0)) ||
    Number(placement.fee_percentage ?? placement.fee ?? 0) ||
    Number(job.fee_percentage ?? job.fee ?? 0) || 0;

  let feePct  = 0;
  let flatFee = 0;
  if (feeIsFlat) {
    // A flat fee is the invoice amount itself (no percentage math).
    flatFee = Number.isFinite(rawFee) && rawFee > 0 ? rawFee : 0;
  } else {
    // Percentage. Values like 0.25 are treated as fractions (→ 25%).
    feePct = rawFee;
    if (!Number.isFinite(feePct) || feePct < 0) feePct = 0;
    if (feePct > 0 && feePct <= 1) feePct = Math.round(feePct * 10000) / 100;
  }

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
  const computedAmt = totalComp * (feePct / 100);
  const invoiceAmt  = flatFee > 0 ? flatFee : computedAmt;

  inv.contingent = {
    feeBasis,
    contractFeePercent: feePct,
    baseSalary,
    year1Bonus,
    totalCompensation:  totalComp,
    invoiceAmount:      Math.round(invoiceAmt * 100) / 100,
  };

  return inv;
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