// lib/extractor.ts
// Extracts a PlacementInvoice from an EES Candidate Placement Invoice Form v2
// workbook. Built for the exact cell layout defined in the v2 template:
//
//   Row  | Column A label                              | Value column
//   -----+---------------------------------------------+--------------
//   4–9  | Recruiter 1–3 Name/Email                    | B
//   12   | Institution (Bank) Name                     | B
//   13   | First Time Client?                          | B   ("Yes"/"No"/checkbox)
//   14   | Bank Holding Name (if different)            | B
//   17–19| HQ Address / City,State,ZIP / Phone         | B
//   22–25| AP Contact Name/Location/Email/Phone        | B
//   29–33| Hiring Officials rows (Name|Position|Email|Phone) — A..D
//   36–43| Candidate fields                            | B
//   46   | Contract Type                               | B   ("Contingent"/"Retained")
//   49   | Fee Calculation Basis                       | B   ("Base Salary Only" / "Base + Year 1 Bonus")
//   50   | Contract Fee Percentage                     | B
//   51   | Base Salary                                 | B
//   52   | Year 1 Bonus                                | B
//   53   | Total Compensation for Fee                  | B   (we recompute)
//   54   | TOTAL INVOICE AMOUNT                        | B   (we recompute)
//   57   | Total Retained Fee Amount                   | B
//   58   | Payment 1 (Start of Search)                 | B
//   59   | Payment 2 (Milestone/Time)                  | B
//   60   | Payment 3 (Upon Placement)                  | B
//   61+  | THIS INVOICE (Which Payment?)               | B   (e.g. "Payment 2" or "2")
//   ?    | Notes                                       | B   (find by label)
//
// We're conservative — anything missing returns blank, and we emit
// warnings rather than throwing. Numeric parsing strips $, commas, %.

import * as XLSX from 'xlsx';
import {
  PlacementInvoice,
  ExtractionResult,
  Recruiter,
  HiringOfficial,
  ContractType,
  FeeBasis,
  RetainedPaymentNumber,
  emptyInvoice,
} from './types';

// ── Cell helpers ─────────────────────────────────────────────────────

type RawSheet = string[][];

/** Read a worksheet to a 2D string array (1-indexed rows, 0-indexed array).
 *
 * IMPORTANT: sheet_to_json only returns rows within the sheet's used range.
 * If the sheet's first used row is row 4, raw[0] = sheet row 4 — which breaks
 * all the 1-based row lookups (cell(raw, 4, 1) reads raw[3], expecting row 4).
 * We fix this by prepending empty rows so that array index N-1 always maps
 * to spreadsheet row N, regardless of where the sheet's used range starts.
 */
function sheetToRaw(ws: XLSX.WorkSheet): RawSheet {
  // Find where the sheet's used range actually starts (0-indexed row)
  const startRow = ws['!ref']
    ? XLSX.utils.decode_range(ws['!ref']).s.r
    : 0;

  const data = XLSX.utils.sheet_to_json<string[]>(ws, {
    header:    1,
    blankrows: true,
    defval:    '',
    raw:       false,
  });

  const rows = data.map((row) =>
    row.map((c) => (c === null || c === undefined ? '' : String(c)))
  );

  // Pad with empty rows so index 0 = sheet row 1
  const padding: RawSheet = Array.from({ length: startRow }, () => []);
  return [...padding, ...rows];
}

/** Get cell value at 1-indexed row, 0-indexed column. Empty string if missing. */
function cell(raw: RawSheet, row: number, col: number): string {
  const r = raw[row - 1];
  if (!r) return '';
  const v = r[col];
  return v == null ? '' : String(v).trim();
}

/** Strip $, commas, % and parse as a number. Returns 0 on failure. */
function parseMoney(s: string): number {
  if (!s) return 0;
  const cleaned = s.replace(/[$,\s]/g, '').replace(/%$/, '');
  const n = parseFloat(cleaned);
  return Number.isFinite(n) ? n : 0;
}

/** Parse a percent string like "30%" or "30" or "0.30" into a percentage number. */
function parsePercent(s: string): number {
  if (!s) return 0;
  const cleaned = s.replace(/[%\s]/g, '');
  const n = parseFloat(cleaned);
  if (!Number.isFinite(n)) return 0;
  // Heuristic: a decimal like 0.30 means 30%
  if (n > 0 && n < 1) return Math.round(n * 1000) / 10;
  return n;
}

/** Best-effort ISO date parse: accepts MM/DD/YYYY, M/D/YY, YYYY-MM-DD, Excel serials. */
function parseDate(s: string): string {
  if (!s) return '';
  const trimmed = s.trim();
  if (!trimmed) return '';

  // Already ISO
  const iso = /^\d{4}-\d{2}-\d{2}$/;
  if (iso.test(trimmed)) return trimmed;

  // M/D/YY or MM/DD/YYYY
  const slash = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/;
  const m = trimmed.match(slash);
  if (m) {
    let [, mm, dd, yyyy] = m;
    if (yyyy.length === 2) yyyy = (parseInt(yyyy, 10) > 50 ? '19' : '20') + yyyy;
    return `${yyyy}-${mm.padStart(2, '0')}-${dd.padStart(2, '0')}`;
  }

  // Excel serial (number of days since 1899-12-30)
  const serial = parseFloat(trimmed);
  if (Number.isFinite(serial) && serial > 25_000 && serial < 80_000) {
    const epoch = new Date(Date.UTC(1899, 11, 30));
    const d = new Date(epoch.getTime() + serial * 86_400_000);
    return d.toISOString().split('T')[0];
  }

  // Fall back to Date parsing
  const d = new Date(trimmed);
  if (!isNaN(d.getTime())) return d.toISOString().split('T')[0];

  return '';
}

/** True if the cell text indicates an affirmative (Yes / checked / true). */
function isYes(s: string): boolean {
  if (!s) return false;
  const raw   = s.trim();
  const lower = raw.toLowerCase();

  // Plain affirmative tokens
  if (['yes', 'y', 'true', '✓', 'x', '☑', '☒'].includes(lower)) return true;

  // Checkbox-style: "☑ Yes  ☐ No" or "☐ Yes  ☑ No" — find which option
  // is preceded by a checked box. We look at the position of ☑ relative
  // to the literal words "Yes" and "No" in the SAME string.
  const hasChecked   = /[☑☒]/.test(raw);
  const hasUnchecked = /☐/.test(raw);
  if (hasChecked && hasUnchecked) {
    const yesIdx = lower.search(/\byes\b/);
    const noIdx  = lower.search(/\bno\b/);
    const checkedIdx = raw.search(/[☑☒]/);
    if (yesIdx >= 0 && noIdx >= 0 && checkedIdx >= 0) {
      // The check belongs to whichever label it's closest to (and before)
      const distToYes = yesIdx >= checkedIdx ? yesIdx - checkedIdx : Infinity;
      const distToNo  = noIdx  >= checkedIdx ? noIdx  - checkedIdx : Infinity;
      return distToYes < distToNo;
    }
  }

  // Last-resort heuristic: contains "yes" but not "no"
  return lower.includes('yes') && !lower.includes('no');
}

/** Find a row index (1-based) matching a label predicate in column A. */
function findLabelRow(raw: RawSheet, predicate: (label: string) => boolean): number {
  for (let i = 0; i < raw.length; i++) {
    const label = (raw[i]?.[0] || '').trim();
    if (predicate(label)) return i + 1;
  }
  return -1;
}

/**
 * Given a cell value containing one or more checkbox-style options
 * (e.g. "☐ Base Salary Only  ☑ Base + Year 1 Bonus"), return the value
 * associated with the checked option. Falls back to the last-resort
 * regex match if no boxes are present.
 *
 * Choices are tested in order — first match wins for the fallback path.
 * The checked-box path looks at the substring that follows ☑ until the
 * next ☐/☑/end of string, and matches against `match`.
 */
function parseCheckboxChoice<T extends string>(
  raw: string,
  choices: Array<{ match: RegExp; value: T }>
): T | '' {
  if (!raw) return '';

  const hasChecked   = /[☑☒]/.test(raw);
  const hasUnchecked = /☐/.test(raw);

  if (hasChecked && hasUnchecked) {
    // Find every checked region (substring from ☑ to the next box or end)
    const checkedRegions: string[] = [];
    const re = /[☑☒]\s*([^☐☑☒]*)/g;
    let m: RegExpExecArray | null;
    while ((m = re.exec(raw)) !== null) {
      checkedRegions.push(m[1]);
    }
    for (const region of checkedRegions) {
      for (const c of choices) {
        if (c.match.test(region)) return c.value;
      }
    }
    // Boxes present but none of the checked regions matched a known
    // option — treat as unset rather than guessing
    return '';
  }

  // No boxes — old-style plain text fallback
  for (const c of choices) {
    if (c.match.test(raw)) return c.value;
  }
  return '';
}

// ── Main extraction ──────────────────────────────────────────────────

export function extractFromWorkbook(
  wb: XLSX.WorkBook,
  fileName: string
): ExtractionResult {
  const warnings: string[] = [];

  // Pick the form sheet — prefer the explicit name, fall back to first.
  const sheetName =
    wb.SheetNames.find((n) => /placement.*invoice|invoice.*form/i.test(n))
    || wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  if (!ws) {
    return {
      invoice:    { fileName },
      confidence: 0,
      warnings:   ['No worksheet found in file'],
    };
  }

  const raw = sheetToRaw(ws);
  const inv: PlacementInvoice = emptyInvoice();
  inv.fileName = fileName;
  inv.raw      = raw;

  // ── Section 1: Recruiters (rows 4–9, value in column B = index 1) ─
  const recruiters: Recruiter[] = [];
  for (const [nameRow, emailRow] of [[4, 5], [6, 7], [8, 9]]) {
    const name  = cell(raw, nameRow,  1);
    const email = cell(raw, emailRow, 1);
    if (name || email) recruiters.push({ name, email });
  }
  inv.recruiters = recruiters;
  if (recruiters.length === 0 || !recruiters[0].email) {
    warnings.push('No recruiter info found (required)');
  }

  // ── Section 2: Client / Bank ──────────────────────────────────────
  inv.institutionName = cell(raw, 12, 1);
  inv.firstTimeClient = isYes(cell(raw, 13, 1));
  inv.bankHoldingName = cell(raw, 14, 1);

  inv.headquarters = {
    mailingAddress: cell(raw, 17, 1),
    cityStateZip:   cell(raw, 18, 1),
    phone:          cell(raw, 19, 1),
  };

  if (inv.firstTimeClient && !inv.headquarters.mailingAddress) {
    warnings.push('First-time client marked but HQ address is missing');
  }

  // ── AP contact ────────────────────────────────────────────────────
  inv.apContact = {
    name:     cell(raw, 22, 1),
    location: cell(raw, 23, 1),
    email:    cell(raw, 24, 1),
    phone:    cell(raw, 25, 1),
  };
  if (!inv.apContact.email) {
    warnings.push('AP Contact Email is required (TO field for invoice email)');
  }

  // ── Hiring officials (rows 29–33, columns A/B/C/D) ────────────────
  const hiring: HiringOfficial[] = [];
  for (let r = 29; r <= 33; r++) {
    const name     = cell(raw, r, 0);
    const position = cell(raw, r, 1);
    const email    = cell(raw, r, 2);
    const phone    = cell(raw, r, 3);
    if (name || email) {
      hiring.push({ name, position, email, phone });
    }
  }
  inv.hiringOfficials = hiring;

  // ── Section 3: Candidate ──────────────────────────────────────────
  inv.candidateFullName      = cell(raw, 36, 1);
  inv.previousInstitution    = cell(raw, 37, 1);
  inv.previousPosition       = cell(raw, 38, 1);
  inv.outOfBuildingDate      = parseDate(cell(raw, 39, 1));
  inv.officialStartDate      = parseDate(cell(raw, 40, 1));
  inv.newPosition            = cell(raw, 41, 1);
  inv.bankLocationMarket     = cell(raw, 42, 1);
  inv.specificBranchLocation = cell(raw, 43, 1);

  if (!inv.candidateFullName) warnings.push('Candidate Full Name is required');
  if (!inv.officialStartDate) warnings.push('Official Start Date is required');

  // ── Section 4: Compensation ───────────────────────────────────────
  const contractTypeText = cell(raw, 46, 1).toLowerCase();
  let contractType: ContractType = '';
  if (contractTypeText.includes('contingent')) contractType = 'contingent';
  else if (contractTypeText.includes('retain')) contractType = 'retained';
  inv.contractType = contractType;

  // Contingent block (rows 49–54)
  const feeBasisRaw = cell(raw, 49, 1);
  let feeBasis: FeeBasis = parseCheckboxChoice(feeBasisRaw, [
    { match: /bonus/i,             value: 'base_plus_bonus' as FeeBasis },
    { match: /base\s*salary\s*only/i, value: 'base_only' as FeeBasis },
    { match: /base/i,              value: 'base_only' as FeeBasis },
  ]);

  const feePct      = parsePercent(cell(raw, 50, 1));
  const baseSalary  = parseMoney(cell(raw, 51, 1));
  const year1Bonus  = parseMoney(cell(raw, 52, 1));
  const totalComp   = feeBasis === 'base_plus_bonus' ? baseSalary + year1Bonus : baseSalary;
  const contingentInvoice = totalComp * (feePct / 100);

  inv.contingent = {
    feeBasis,
    contractFeePercent: feePct,
    baseSalary,
    year1Bonus,
    totalCompensation:  totalComp,
    invoiceAmount:      Math.round(contingentInvoice * 100) / 100,
  };

  // Retained block (rows 57–61+)
  const totalRetained = parseMoney(cell(raw, 57, 1));
  const p1            = parseMoney(cell(raw, 58, 1));
  const p2            = parseMoney(cell(raw, 59, 1));
  const p3            = parseMoney(cell(raw, 60, 1));

  // "THIS INVOICE (Which Payment?)" — search a few rows after 60 for it,
  // since the form may push it down depending on row content.
  let thisPayment: RetainedPaymentNumber = null;
  let retainedInvoice = 0;
  const thisRow = findLabelRow(raw, (l) => /this\s+invoice/i.test(l));
  if (thisRow > 0) {
    const v = cell(raw, thisRow, 1);
    if (/(^|\b)1\b|payment\s*1|start/i.test(v))      { thisPayment = 1; retainedInvoice = p1; }
    else if (/(^|\b)2\b|payment\s*2|milestone/i.test(v)) { thisPayment = 2; retainedInvoice = p2; }
    else if (/(^|\b)3\b|payment\s*3|placement/i.test(v)) { thisPayment = 3; retainedInvoice = p3; }
    else {
      // Could also be a literal $ amount
      const amt = parseMoney(v);
      if (amt > 0) retainedInvoice = amt;
    }
  }

  inv.retained = {
    totalRetainedFee:   totalRetained,
    payment1:           p1,
    payment2:           p2,
    payment3:           p3,
    thisInvoicePayment: thisPayment,
    invoiceAmount:      Math.round(retainedInvoice * 100) / 100,
  };

  if (contractType === 'contingent') {
    if (!feePct)     warnings.push('Contingent contract: Contract Fee % is missing');
    if (!baseSalary) warnings.push('Contingent contract: Base Salary is missing');
  } else if (contractType === 'retained') {
    if (!totalRetained)             warnings.push('Retained contract: Total Retained Fee is missing');
    if (thisPayment === null)       warnings.push('Retained contract: THIS INVOICE payment selection is missing');
  } else {
    warnings.push('Contract Type is not set (Contingent or Retained)');
  }

  // ── Section 5: Notes ──────────────────────────────────────────────
  const notesRow = findLabelRow(raw, (l) => /^notes?($|\W|\s)|special\s+instructions/i.test(l));
  if (notesRow > 0) {
    inv.notes = cell(raw, notesRow, 1);
  }

  // ── Confidence score ──────────────────────────────────────────────
  // Based on how many of the core required fields were extracted.
  const checks = [
    !!inv.recruiters[0]?.email,
    !!inv.institutionName,
    !!inv.apContact.email,
    !!inv.candidateFullName,
    !!inv.officialStartDate,
    !!inv.newPosition,
    !!inv.contractType,
    contractType === 'contingent'
      ? !!inv.contingent.invoiceAmount
      : contractType === 'retained'
        ? !!inv.retained.invoiceAmount
        : false,
  ];
  const confidence = checks.filter(Boolean).length / checks.length;

  return { invoice: inv, confidence, warnings };
}