// lib/loxo.ts
// Loxo REST API client
// Agency: eggers-executive-search
// Base URL: https://pod4.app.loxo.co/api/eggers-executive-search/

const AGENCY_SLUG = process.env.LOXO_AGENCY_SLUG ?? 'eggers-executive-search';
const BASE        = `https://pod4.app.loxo.co/api/${AGENCY_SLUG}`;

export interface LoxoPlacement {
  id:                    number;
  job_id?:               number;   // Optional — not always present on the detail record
  person_id?:            number;   // Optional — guard before use
  start_date?:           string;
  salary?:               number;
  bonus?:                number;
  notes?:                string;
  dynamic_fields?:       LoxoDynamicField[];
  out_of_building_date?: string;
  first_time_client?:    boolean;
}

export interface LoxoJob {
  id:               number;
  title?:           string;
  location?:        string;
  office_location?: string;
  company_id:       number;
  job_owners?:      LoxoUser[];
  job_contacts?:    LoxoJobContact[];
}

export interface LoxoPerson {
  id:                    number;
  full_name?:            string;
  first_name?:           string;
  last_name?:            string;
  emails?:               { email: string }[];
  phones?:               { phone: string }[];
  person_job_profiles?:  LoxoJobProfile[];
}

export interface LoxoCompany {
  id:                  number;
  name?:               string;
  parent_company_name?: string;
  company_addresses?:  LoxoAddress[];
  company_phones?:     { number: string }[];
  company_emails?:     { email: string }[];
  company_people?:     LoxoCompanyPerson[];
}

export interface LoxoUser        { name?: string; email?: string; }
export interface LoxoJobContact  { name?: string; title?: string; email?: string; phone?: string; }
export interface LoxoJobProfile  { company_name?: string; title?: string; current?: boolean; }
export interface LoxoAddress     { address_1?: string; city?: string; state?: string; zip?: string; }
export interface LoxoCompanyPerson { name?: string; title?: string; email?: string; phone?: string; location?: string; }
export interface LoxoDynamicField  { name?: string; slug?: string; value?: string | number | boolean; }

async function loxoGet<T>(path: string): Promise<T> {
  const apiKey = process.env.LOXO_API_KEY;
  if (!apiKey) throw new Error('LOXO_API_KEY is not set in environment variables.');

  const url = `${BASE}/${path}`;
  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${apiKey}`, Accept: 'application/json' },
    cache: 'no-store',
  });

  if (!res.ok) {
    const err = await res.text().catch(() => res.statusText);
    throw new Error(`Loxo GET /${path} → ${res.status}: ${err}`);
  }
  return res.json() as Promise<T>;
}

export async function getPlacement(id: number): Promise<LoxoPlacement> {
  return loxoGet<LoxoPlacement>(`placements/${id}`);
}

// NOTE: Always check that job_id is defined before calling this.
// Placements can have no associated job, in which case getJob will 404.
export async function getJob(id: number): Promise<LoxoJob> {
  return loxoGet<LoxoJob>(`jobs/${id}`);
}

export async function getPerson(id: number): Promise<LoxoPerson> {
  return loxoGet<LoxoPerson>(`people/${id}`);
}

export async function getCompany(id: number): Promise<LoxoCompany> {
  return loxoGet<LoxoCompany>(`companies/${id}`);
}

// ── Hired-stage verification ──────────────────────────────────────────
// A Loxo placement RECORD is created when a candidate is moved to the
// Hired stage — but the record survives if they're later moved back
// (e.g. to Rejected). So a placement existing does NOT mean the person
// is currently hired. The authoritative signal is the candidacy's
// current workflow stage on that job: GET jobs/{job_id}/candidates/{person_id}.

export async function getJobCandidate(jobId: number, personId: number): Promise<Record<string, unknown>> {
  return loxoGet<Record<string, unknown>>(`jobs/${jobId}/candidates/${personId}`);
}

// Look up a person's candidacies on a job via the candidates INDEX
// endpoint with its person_id filter. This is the reliable lookup —
// the show endpoint's {id} is the candidacy id (not the person id),
// so fetching it with a person id 404s even for real candidates.
export async function listJobCandidacies(jobId: number, personId: number): Promise<unknown[]> {
  const raw = await loxoGet<unknown>(`jobs/${jobId}/candidates?person_id=${personId}&per_page=50`);
  if (Array.isArray(raw)) return raw;
  if (raw && typeof raw === 'object') {
    const obj = raw as Record<string, unknown>;
    for (const key of ['candidates', 'results', 'data', 'items']) {
      if (Array.isArray(obj[key])) return obj[key] as unknown[];
    }
  }
  return [];
}

export type HiredVerdict = 'hired' | 'not_hired' | 'unknown';

const HIRED_RE = /hire|placed|placement/i;

// Pull stage-ish names out of a candidacy payload without assuming an
// exact schema (Loxo's OpenAPI spec doesn't publish response shapes).
// Explicit stage fields are authoritative; activity-type names are only
// used as a POSITIVE signal (latest activity can be "Left Voicemail"
// while the stage is Hired, so activities must never count against).
function collectNames(obj: unknown, keys: RegExp, depth = 0): string[] {
  if (!obj || typeof obj !== 'object' || depth > 3) return [];
  const out: string[] = [];
  for (const [k, v] of Object.entries(obj as Record<string, unknown>)) {
    if (keys.test(k)) {
      if (typeof v === 'string') out.push(v);
      else if (v && typeof v === 'object' && typeof (v as any).name === 'string') out.push((v as any).name);
    }
    if (v && typeof v === 'object') out.push(...collectNames(v, keys, depth + 1));
  }
  return out;
}

export function assessCandidacy(candidacy: unknown): { verdict: HiredVerdict; stageNames: string[] } {
  const stageNames    = collectNames(candidacy, /(workflow_stage|pipeline_stage|^stage$|stage_name|job_stage)/i);
  const activityNames = collectNames(candidacy, /(activity_type|latest_activity)/i);

  if ([...stageNames, ...activityNames].some((n) => HIRED_RE.test(n))) {
    return { verdict: 'hired', stageNames };
  }
  if (stageNames.length > 0) {
    // We positively found the current stage and it isn't Hired/Placed
    return { verdict: 'not_hired', stageNames };
  }
  return { verdict: 'unknown', stageNames: activityNames };
}

// Verify whether a placement's candidate is CURRENTLY hired on that job.
// Conservative: only explicit evidence produces 'not_hired'; any
// ambiguity or transient failure produces 'unknown' (treated as hired
// by callers so real placements are never hidden by guesswork).
export async function checkPlacementHired(p: {
  id: number; job_id?: number; person_id?: number;
}): Promise<{ verdict: HiredVerdict; detail: string }> {
  if (!p.job_id || !p.person_id) {
    return { verdict: 'unknown', detail: 'placement has no job_id/person_id' };
  }
  let candidacies: unknown[];
  try {
    candidacies = await listJobCandidacies(p.job_id, p.person_id);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    return { verdict: 'unknown', detail: `candidacy lookup failed: ${msg}` };
  }

  if (candidacies.length === 0) {
    // Lookup SUCCEEDED and the person has no candidacy on this job —
    // they were removed from the job's pipeline entirely.
    return { verdict: 'not_hired', detail: 'no candidacy on job (removed from pipeline)' };
  }

  // A person can have multiple candidacy entries; hired on ANY counts.
  let sawExplicitStage = false;
  const allNames: string[] = [];
  for (const c of candidacies) {
    const { verdict, stageNames } = assessCandidacy(c);
    allNames.push(...stageNames);
    if (verdict === 'hired')     return { verdict: 'hired', detail: stageNames.join(', ') || 'hired signal' };
    if (verdict === 'not_hired') sawExplicitStage = true;
  }
  if (sawExplicitStage) {
    return { verdict: 'not_hired', detail: allNames.join(', ') || 'explicit non-hired stage' };
  }
  return { verdict: 'unknown', detail: allNames.join(', ') || 'no stage field found' };
}

export async function listDynamicFields(): Promise<LoxoDynamicField[]> {
  const data = await loxoGet<LoxoDynamicField[] | { dynamic_fields: LoxoDynamicField[] }>('dynamic_fields');
  return Array.isArray(data) ? data : (data as { dynamic_fields: LoxoDynamicField[] }).dynamic_fields ?? [];
}

export function customField<T>(
  fields: LoxoDynamicField[] | undefined,
  slugOrName: string,
  defaultValue: T
): T {
  if (!fields?.length) return defaultValue;
  const f = fields.find((x) => x.slug === slugOrName || x.name === slugOrName);
  return f?.value != null ? (f.value as unknown as T) : defaultValue;
}

// ── List placements (cursor-based pagination) ─────────────────────────
// The Loxo placements endpoint uses scroll_id for pagination.
// page/per_page are NOT supported — they cause a 422 error.
//
// Use the `query` param (Lucene syntax) to filter by date, e.g.:
//   query: 'created_at:[2025-05-01 TO *]'
export interface LoxoPlacementListItem {
  id:          number;
  job_id?:     number;
  person_id?:  number;
  start_date?: string;
  salary?:     number;
  status?:     string;
  created_at?: string;
  person?:     { id?: number; name?: string; full_name?: string };
  job?:        { id?: number; title?: string; company?: { name?: string } };
  company?:    { name?: string };
}

export async function listPlacements(options: {
  scrollId?: string;
  jobId?: number;
  query?: string;
} = {}): Promise<{ placements: LoxoPlacementListItem[]; total: number; scrollId?: string }> {
  const params = new URLSearchParams();
  if (options.scrollId) params.set('scroll_id', options.scrollId);
  if (options.jobId)    params.set('job_id', String(options.jobId));
  if (options.query)    params.set('query', options.query);

  const qs   = params.toString();
  const path = `placements${qs ? `?${qs}` : ''}`;

  const data = await loxoGet<Record<string, unknown>>(path);

  const list: LoxoPlacementListItem[] =
    (data.placements as LoxoPlacementListItem[]) ??
    (data.data       as LoxoPlacementListItem[]) ??
    (data.results    as LoxoPlacementListItem[]) ??
    [];
  const total    = (data.total as number) ?? (data.total_count as number) ?? list.length;
  const scrollId = (data.scroll_id as string | undefined) ?? undefined;

  return { placements: list, total, scrollId };
}