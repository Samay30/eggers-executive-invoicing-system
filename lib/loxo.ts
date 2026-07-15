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
  // Some Loxo responses nest the candidate here instead of a flat person_id.
  // Always resolve with `placement.person_id ?? placement.person?.id`.
  person?:               { id?: number };
  start_date?:           string;
  end_date?:             string;
  salary?:               number;
  bonus?:                number;
  notes?:                string;
  fee?:                  number | string;
  fee_type?:             string;   // "Percentage" | "Flat" / "Fixed" (Loxo placement form)
  fee_percentage?:       number | string;
  currency?:             string;
  placement_type?:       string;   // e.g. "Full Time"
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
  // Fee fields — names vary by tenant configuration
  fee?:             number | string;
  fee_type?:        string;
  fee_percentage?:  number | string;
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

async function loxoGet<T>(path: string, isRetry = false): Promise<T> {
  const apiKey = process.env.LOXO_API_KEY;
  if (!apiKey) throw new Error('LOXO_API_KEY is not set in environment variables.');

  const url = `${BASE}/${path}`;
  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${apiKey}`, Accept: 'application/json' },
    cache: 'no-store',
  });

  // Loxo rate limit (429). Respect Retry-After if it sends one; otherwise
  // wait a short fixed interval. Only ONE retry per call — if Loxo is
  // genuinely rate-limited, hammering it again immediately just makes the
  // limit window worse, and callers already handle a thrown error (either
  // via their own .catch(() => null) for optional data, or by degrading to
  // a bare-bones notification — see the webhook/scan routes).
  if (res.status === 429 && !isRetry) {
    const retryAfterHeader = res.headers.get('retry-after');
    const waitMs = Math.min(5000, Math.max(500, (Number(retryAfterHeader) || 1) * 1000));
    console.warn(`[loxo] 429 rate limited on GET /${path} — waiting ${waitMs}ms then retrying once`);
    await new Promise((resolve) => setTimeout(resolve, waitMs));
    return loxoGet<T>(path, true);
  }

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

// getPerson, tolerant of failure — returns null instead of throwing so a
// candidate name lookup failing (rate limit, bad ID, etc.) never takes down
// the whole notification. loxoGet already retries once on a 429 internally,
// so no extra retry loop is added here on top of that.
export async function getPersonWithRetry(id: number): Promise<LoxoPerson | null> {
  try {
    return await getPerson(id);
  } catch (err) {
    console.warn(`[loxo] getPerson(${id}) failed:`, err instanceof Error ? err.message : err);
    return null;
  }
}

export async function getCompany(id: number): Promise<LoxoCompany> {
  return loxoGet<LoxoCompany>(`companies/${id}`);
}

// ── Hired-stage verification ──────────────────────────────────────────
// A Loxo placement RECORD is created when a candidate is moved to the
// Hired stage — but the record survives if they're later moved back
// (e.g. to Rejected). So a placement existing does NOT mean the person
// is currently hired. The authoritative signal is the candidacy's
// current workflow stage on that job.
//
// Two Loxo quirks this code handles:
//  1. Stages are often stored as numeric IDs (workflow_stage_id), not
//     names — so we load the id→name dictionaries from the
//     workflow_stages and activity_types endpoints (cached 10 min).
//  2. Query-param filters on the candidates endpoint can't be trusted,
//     so we fetch the job's candidate list and match the person locally.

export type HiredVerdict = 'hired' | 'not_hired' | 'unknown';

const HIRED_RE      = /hire|placed|placement/i;
const STAGE_KEYS    = /(workflow_stage|pipeline_stage|job_stage|(^|_)stage(_id|_name)?$)/i;
const ACTIVITY_KEYS = /(activity_type|latest_activity)/i;

// — Stage name dictionaries (id → name), cached per server instance —
export interface LoxoStageDict {
  workflow: Map<number, string>;
  activity: Map<number, string>;
}
let stageDictCache: { dict: LoxoStageDict; at: number } | null = null;

async function fetchNameMap(path: string, listKeys: string[]): Promise<Map<number, string>> {
  const map = new Map<number, string>();
  try {
    const raw = await loxoGet<unknown>(path);
    let list: unknown[] = Array.isArray(raw) ? raw : [];
    if (!Array.isArray(raw) && raw && typeof raw === 'object') {
      const obj = raw as Record<string, unknown>;
      for (const k of listKeys) {
        if (Array.isArray(obj[k])) { list = obj[k] as unknown[]; break; }
      }
    }
    for (const item of list) {
      const it = item as Record<string, unknown> | null;
      if (it && it.id != null && typeof it.name === 'string') map.set(Number(it.id), it.name);
    }
  } catch (err) {
    console.warn(`[loxo] could not load ${path}:`, err instanceof Error ? err.message : err);
  }
  return map;
}

export async function getStageDictionaries(): Promise<LoxoStageDict> {
  if (stageDictCache && Date.now() - stageDictCache.at < 10 * 60 * 1000) return stageDictCache.dict;
  const [workflow, activity] = await Promise.all([
    fetchNameMap('workflow_stages', ['workflow_stages', 'results', 'data', 'items']),
    fetchNameMap('activity_types',  ['activity_types',  'results', 'data', 'items']),
  ]);
  const dict = { workflow, activity };
  stageDictCache = { dict, at: Date.now() };
  return dict;
}

// — Candidate list for a job (paginated, capped) —
export async function getJobCandidates(jobId: number): Promise<Record<string, unknown>[]> {
  const out: Record<string, unknown>[] = [];
  let scrollId: string | undefined;
  for (let page = 0; page < 4; page++) {
    const qs  = scrollId ? `?scroll_id=${encodeURIComponent(scrollId)}` : '';
    const raw = await loxoGet<unknown>(`jobs/${jobId}/candidates${qs}`);
    let list: unknown[] = Array.isArray(raw) ? raw : [];
    let next: string | undefined;
    if (!Array.isArray(raw) && raw && typeof raw === 'object') {
      const obj = raw as Record<string, unknown>;
      for (const k of ['candidates', 'results', 'data', 'items']) {
        if (Array.isArray(obj[k])) { list = obj[k] as unknown[]; break; }
      }
      if (typeof obj.scroll_id === 'string' && obj.scroll_id) next = obj.scroll_id;
    }
    out.push(...(list.filter((x) => x && typeof x === 'object') as Record<string, unknown>[]));
    if (!next || list.length === 0 || out.length >= 200) break;
    scrollId = next;
  }
  return out;
}

function candidacyBelongsTo(c: Record<string, unknown>, personId: number): boolean {
  if (Number(c.person_id) === personId) return true;
  const person = c.person as Record<string, unknown> | undefined;
  if (person && Number(person.id) === personId) return true;
  return false;
}

// — Generic scanners (schema-agnostic; Loxo doesn't publish shapes) —
function collectNames(obj: unknown, keys: RegExp, depth = 0): string[] {
  if (!obj || typeof obj !== 'object' || depth > 3) return [];
  const out: string[] = [];
  for (const [k, v] of Object.entries(obj as Record<string, unknown>)) {
    if (keys.test(k)) {
      if (typeof v === 'string') out.push(v);
      else if (v && typeof v === 'object' && typeof (v as Record<string, unknown>).name === 'string') {
        out.push((v as Record<string, unknown>).name as string);
      }
    }
    if (v && typeof v === 'object') out.push(...collectNames(v, keys, depth + 1));
  }
  return out;
}

function collectIds(obj: unknown, keys: RegExp, depth = 0): number[] {
  if (!obj || typeof obj !== 'object' || depth > 3) return [];
  const out: number[] = [];
  for (const [k, v] of Object.entries(obj as Record<string, unknown>)) {
    if (keys.test(k)) {
      if (typeof v === 'number') out.push(v);
      else if (v && typeof v === 'object') {
        const vo = v as Record<string, unknown>;
        if (typeof vo.id === 'number' && typeof vo.name !== 'string') out.push(vo.id);
      }
    }
    if (v && typeof v === 'object') out.push(...collectIds(v, keys, depth + 1));
  }
  return out;
}

// Assess a single candidacy. Explicit stage fields are authoritative;
// activity-type names are only a POSITIVE signal (latest activity can be
// "Left Voicemail" while the stage is Hired, so activities must never
// count against a candidate).
export function assessCandidacy(candidacy: unknown, dict?: LoxoStageDict): { verdict: HiredVerdict; stageNames: string[]; activityNames: string[] } {
  const stageNames = [
    ...collectNames(candidacy, STAGE_KEYS),
    ...collectIds(candidacy, STAGE_KEYS).map((id) => dict?.workflow.get(id)).filter((n): n is string => !!n),
  ];
  const activityNames = [
    ...collectNames(candidacy, ACTIVITY_KEYS),
    ...collectIds(candidacy, ACTIVITY_KEYS).map((id) => dict?.activity.get(id)).filter((n): n is string => !!n),
  ];

  if ([...stageNames, ...activityNames].some((n) => HIRED_RE.test(n))) {
    return { verdict: 'hired', stageNames, activityNames };
  }
  if (stageNames.length > 0) {
    return { verdict: 'not_hired', stageNames, activityNames };
  }
  return { verdict: 'unknown', stageNames, activityNames };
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

  let candidates: Record<string, unknown>[];
  let dict: LoxoStageDict;
  try {
    [candidates, dict] = await Promise.all([
      getJobCandidates(p.job_id),
      getStageDictionaries(),
    ]);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    return { verdict: 'unknown', detail: `candidacy lookup failed: ${msg}` };
  }

  if (candidates.length === 0) {
    // Could be an empty job OR an unexpected response shape — don't guess
    return { verdict: 'unknown', detail: 'job candidate list came back empty' };
  }

  const mine = candidates.filter((c) => candidacyBelongsTo(c, p.person_id as number));
  if (mine.length === 0) {
    // The job HAS candidates and this person isn't among them —
    // they were removed from the job's pipeline entirely.
    return { verdict: 'not_hired', detail: `person not on job pipeline (${candidates.length} candidates checked)` };
  }

  // A person can have multiple candidacy entries; hired on ANY counts.
  let sawExplicitStage = false;
  const allNames: string[] = [];
  for (const c of mine) {
    const { verdict, stageNames, activityNames } = assessCandidacy(c, dict);
    allNames.push(...stageNames, ...activityNames);
    if (verdict === 'hired')     return { verdict: 'hired', detail: [...stageNames, ...activityNames].join(', ') || 'hired signal' };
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