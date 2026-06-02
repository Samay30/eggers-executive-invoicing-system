// lib/loxoMapper.ts
// Converts raw Loxo API responses (placement + job + person + company)
// into the PlacementInvoice type used by the rest of the EES system.
//
// ── Custom field slugs ────────────────────────────────────────────────
// Run GET /api/loxo/fields to see the exact slugs in your Loxo account.
// Update the SLUG_* constants below to match what your account uses.
//
// Common slug examples:
//   contract_type       → "Contingent" or "Retained"
//   fee_percentage      → e.g. 28 (number)
//   fee_basis           → "Base Only" or "Base + Year 1 Bonus"
//   out_of_building_date → "2025-04-15" (string)
//   first_time_client   → true/false (boolean)

import {
  LoxoPlacement,
  LoxoJob,
  LoxoPerson,
  LoxoCompany,
  customField,
} from './loxo';
import { PlacementInvoice, emptyInvoice, ContractType, FeeBasis } from './types';

// ── UPDATE THESE after running /api/loxo/fields ───────────────────────
const SLUG_CONTRACT_TYPE        = 'contract_type';
const SLUG_FEE_PERCENTAGE       = 'fee_percentage';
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

  // ── Recruiters (from job.job_owners) ─────────────────────────────
  inv.recruiters = (job.job_owners ?? []).slice(0, 3).map((u) => ({
    name:  u.name  ?? '',
    email: u.email ?? '',
  }));

  // ── Client / bank (from company) ─────────────────────────────────
  inv.institutionName = company.name ?? '';
  inv.bankHoldingName = company.parent_company_name ?? '';

  const addr = company.company_addresses?.[0];
  inv.headquarters = {
    mailingAddress: addr?.address_1 ?? '',
    cityStateZip:   addr
      ? `${addr.city ?? ''}, ${addr.state ?? ''} ${addr.zip ?? ''}`.trim()
      : '',
    phone: company.company_phones?.[0]?.number ?? '',
  };

  // ── First-time client ─────────────────────────────────────────────
  inv.firstTimeClient =
    placement.first_time_client ??
    (customField<boolean>(df, SLUG_FIRST_TIME_CLIENT, false) as boolean);

  // ── AP contact — find the billing/AP person in company.company_people ─
  const apPerson = findApContact(company.company_people ?? []);
  inv.apContact = {
    name:     apPerson?.name     ?? '',
    location: apPerson?.location ?? '',
    email:    apPerson?.email    ?? '',
    phone:    apPerson?.phone    ?? '',
  };

  // ── Hiring officials (from job.job_contacts) ──────────────────────
  inv.hiringOfficials = (job.job_contacts ?? []).slice(0, 5).map((c) => ({
    name:     c.name  ?? '',
    position: c.title ?? '',
    email:    c.email ?? '',
    phone:    c.phone ?? '',
  }));

  // ── Candidate info ────────────────────────────────────────────────
  inv.candidateFullName =
    person.full_name ??
    `${person.first_name ?? ''} ${person.last_name ?? ''}`.trim();

  const prevProfile = (person.person_job_profiles ?? []).find((p) => !p.current)
    ?? person.person_job_profiles?.[0];
  inv.previousInstitution = prevProfile?.company_name ?? '';
  inv.previousPosition    = prevProfile?.title        ?? '';

  inv.officialStartDate =
    toIso(placement.start_date) ?? '';

  inv.outOfBuildingDate =
    toIso(placement.out_of_building_date) ??
    toIso(customField<string>(df, SLUG_OUT_OF_BUILDING_DATE, '')) ??
    '';

  inv.newPosition            = job.title           ?? '';
  inv.bankLocationMarket     = job.location         ?? '';
  inv.specificBranchLocation = job.office_location  ?? '';

  inv.notes = placement.notes ?? '';

  // ── Compensation ──────────────────────────────────────────────────
  const contractTypeRaw = customField<string>(df, SLUG_CONTRACT_TYPE, '').toLowerCase();
  let contractType: ContractType = '';
  if (contractTypeRaw.includes('contingent')) contractType = 'contingent';
  else if (contractTypeRaw.includes('retain'))   contractType = 'retained';
  inv.contractType = contractType;

  const feePct      = Number(customField(df, SLUG_FEE_PERCENTAGE, 0));
  const feeBasisRaw = customField<string>(df, SLUG_FEE_BASIS, '').toLowerCase();
  const feeBasis: FeeBasis =
    feeBasisRaw.includes('bonus') ? 'base_plus_bonus'
    : feeBasisRaw.includes('base') ? 'base_only'
    : '';

  const baseSalary = placement.salary  ?? 0;
  const year1Bonus = placement.bonus   ?? 0;
  const totalComp  = feeBasis === 'base_plus_bonus' ? baseSalary + year1Bonus : baseSalary;
  const invoiceAmt = totalComp * (feePct / 100);

  inv.contingent = {
    feeBasis,
    contractFeePercent: feePct,
    baseSalary,
    year1Bonus,
    totalCompensation: totalComp,
    invoiceAmount: Math.round(invoiceAmt * 100) / 100,
  };

  // Retained fields stay as zero defaults unless contract type is retained
  // (retained fee data lives in custom fields — add slugs as needed)

  return inv;
}

// ── Helpers ───────────────────────────────────────────────────────────

/** Find the AP/billing contact in company_people.
 *  Prefers anyone whose title contains "billing", "payable", or "AP".
 *  Falls back to the first contact. */
function findApContact(people: NonNullable<LoxoCompany['company_people']>[number][]) {
  return (
    people.find((p) => /billing|payable|^ap\b/i.test(p.title ?? '')) ??
    people[0]
  );
}

/** Convert Loxo date strings (various formats) to ISO YYYY-MM-DD or undefined. */
function toIso(s?: string): string | undefined {
  if (!s) return undefined;
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const d = new Date(s);
  if (!isNaN(d.getTime())) return d.toISOString().split('T')[0];
  return undefined;
}
