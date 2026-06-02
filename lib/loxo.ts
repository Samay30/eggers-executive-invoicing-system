// lib/loxo.ts
// Loxo REST API client — wraps the 4 GET calls needed to fill the invoice form.
// Docs: https://loxo.readme.io/reference/loxo-api
// Base URL: https://{agency_slug}.app.loxo.co/api/
// Auth: Bearer token via LOXO_API_KEY env var

const BASE = `https://${process.env.LOXO_AGENCY_SLUG}.app.loxo.co/api`;

// ── Raw Loxo response shapes (partial — only fields we use) ───────────

export interface LoxoPlacement {
  id:                   number;
  job_id:               number;
  person_id:            number;
  start_date?:          string;
  salary?:              number;
  bonus?:               number;
  notes?:               string;
  dynamic_fields?:      LoxoDynamicField[];
  out_of_building_date?: string;
  first_time_client?:   boolean;
}

export interface LoxoJob {
  id:           number;
  title?:       string;
  location?:    string;
  office_location?: string;
  company_id:   number;
  job_owners?:  LoxoUser[];
  job_contacts?: LoxoJobContact[];
}

export interface LoxoPerson {
  id:                   number;
  full_name?:           string;
  first_name?:          string;
  last_name?:           string;
  emails?:              { email: string }[];
  phones?:              { phone: string }[];
  person_job_profiles?: LoxoJobProfile[];
}

export interface LoxoCompany {
  id:                number;
  name?:             string;
  parent_company_name?: string;
  company_addresses?: LoxoAddress[];
  company_phones?:    { number: string }[];
  company_emails?:    { email: string }[];
  company_people?:    LoxoCompanyPerson[];
}

export interface LoxoUser {
  name?:  string;
  email?: string;
}

export interface LoxoJobContact {
  name?:  string;
  title?: string;
  email?: string;
  phone?: string;
  contact_type?: string;
}

export interface LoxoJobProfile {
  company_name?: string;
  title?:        string;
  current?:      boolean;
}

export interface LoxoAddress {
  address_1?:  string;
  city?:       string;
  state?:      string;
  zip?:        string;
}

export interface LoxoCompanyPerson {
  name?:     string;
  title?:    string;
  email?:    string;
  phone?:    string;
  location?: string;
}

export interface LoxoDynamicField {
  name?:  string;
  slug?:  string;
  value?: string | number | boolean;
}

// ── HTTP helper ───────────────────────────────────────────────────────

async function loxoGet<T>(path: string): Promise<T> {
  const apiKey = process.env.LOXO_API_KEY;
  if (!apiKey) throw new Error('LOXO_API_KEY is not configured.');

  const url = `${BASE}/${path}`;
  const res = await fetch(url, {
    headers: {
      Authorization: `Bearer ${apiKey}`,
      Accept: 'application/json',
    },
    // Next.js — don't cache Loxo responses
    cache: 'no-store',
  });

  if (!res.ok) {
    const err = await res.text().catch(() => res.statusText);
    throw new Error(`Loxo GET ${path} failed ${res.status}: ${err}`);
  }

  return res.json() as Promise<T>;
}

// ── The 4 core calls ──────────────────────────────────────────────────

/** Call 1 — GET /{slug}/placements/{id}
 *  Returns salary, bonus, start_date, person_id, job_id, dynamic_fields
 */
export async function getPlacement(id: number): Promise<LoxoPlacement> {
  return loxoGet<LoxoPlacement>(`placements/${id}`);
}

/** Call 2 — GET /{slug}/jobs/{id}
 *  Returns title, location, company_id, job_owners (recruiters), job_contacts
 */
export async function getJob(id: number): Promise<LoxoJob> {
  return loxoGet<LoxoJob>(`jobs/${id}`);
}

/** Call 3 — GET /{slug}/people/{id}
 *  Returns full_name, person_job_profiles (previous employer/title)
 */
export async function getPerson(id: number): Promise<LoxoPerson> {
  return loxoGet<LoxoPerson>(`people/${id}`);
}

/** Call 4 — GET /{slug}/companies/{id}
 *  Returns name, company_addresses, company_people (AP contact)
 */
export async function getCompany(id: number): Promise<LoxoCompany> {
  return loxoGet<LoxoCompany>(`companies/${id}`);
}

// ── One-time setup: list dynamic fields ──────────────────────────────
/** Call this once (or via /api/loxo/fields) to discover your custom field slugs.
 *  Look for slugs matching contract_type, fee_percentage, fee_basis, etc.
 */
export async function listDynamicFields(): Promise<LoxoDynamicField[]> {
  const data = await loxoGet<LoxoDynamicField[] | { dynamic_fields: LoxoDynamicField[] }>('dynamic_fields');
  return Array.isArray(data) ? data : (data as { dynamic_fields: LoxoDynamicField[] }).dynamic_fields ?? [];
}

// ── Custom field lookup helper ────────────────────────────────────────
/** Pull a value from a dynamic_fields array by slug or name.
 *  Falls back to `defaultValue` if not found.
 *  Slugs to check (update these after running /api/loxo/fields):
 *    contract_type, fee_percentage, fee_basis, out_of_building_date
 */
export function customField<T>(
  fields: LoxoDynamicField[] | undefined,
  slugOrName: string,
  defaultValue: T
): T {
  if (!fields?.length) return defaultValue;
  const f = fields.find(
    (x) => x.slug === slugOrName || x.name === slugOrName
  );
  return f?.value != null ? (f.value as unknown as T) : defaultValue;
}
