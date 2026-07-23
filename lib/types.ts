// lib/types.ts
// Data model for the EES Candidate Placement Invoice system, v2.
// Mirrors EES_Candidate_Placement_Invoice_Form_v2.xlsx and the spec in
// EES_Placement_Invoice_Implementation_Guide_UPDATED.docx.

// ── Recruiters ───────────────────────────────────────────────────────
// Up to three recruiters per placement (split / three-way splits).
// Recruiter 1 is required; 2 and 3 are optional.

export interface Recruiter {
  name:  string;
  email: string;
}

// ── Hiring Officials / HR contacts ───────────────────────────────────
// Up to five contacts, all CC'd on the invoice email.

export interface HiringOfficial {
  name:     string;
  position: string;
  email:    string;
  phone:    string;
}

// ── Headquarters (first-time clients only) ───────────────────────────

export interface HeadquartersInfo {
  mailingAddress: string;
  cityStateZip:   string;
  phone:          string;
}

// ── Accounts Payable / billing contact ───────────────────────────────
// This is the ONLY recipient in the TO field of the approval email.

export interface APContact {
  name:     string;
  location: string;
  email:    string;
  phone:    string;
}

// ── Client Invoice Information (manual entry) ────────────────────────
// A self-contained, manually-filled section that mirrors the "Client
// Invoice Information" form in the placement email (see screenshots).
// It is intentionally separate from the extracted apContact / headquarters
// / hiringOfficials fields so that adding it can never affect invoice
// generation, the tracker, or the email body — it is purely supplemental
// data the user types in.

export type YesNo = 'yes' | 'no' | '';

// A single Hiring Official / HR Contact row from the form.
export interface ClientInvoiceContact {
  name:      string;
  position:  string;   // Position / Title
  email:     string;
  phone:     string;
  invoiceCc: YesNo;    // "Invoice CC?"
  // Physical mailing address (Street, City, State, ZIP) for this stakeholder,
  // so a recruiter can address a thank-you envelope from the placement
  // follow-up reminder. Optional for back-compat with invoices/bank-directory
  // snapshots stored before this field existed.
  address?:  string;
}

export interface ClientInvoiceInfo {
  // "1st Placement with Client?"  Yes → fill Bank HQ & AP/Billing below.
  firstPlacementWithClient: YesNo;

  // IF YES — Bank Headquarters
  bankHeadquarters: {
    bankName: string;
    address:  string;  // Street, City, State, ZIP
  };

  // IF YES — Accounts Payable / Billing Contact
  apBillingContact: {
    name:    string;
    address: string;   // Street, City, State, ZIP
    phone:   string;
    email:   string;
  };

  // Hiring Official / HR Contacts 1–3 (exactly 3 rows, as in the form).
  hiringContacts: ClientInvoiceContact[];
}

export function emptyClientInvoiceContact(): ClientInvoiceContact {
  return { name: '', position: '', email: '', phone: '', invoiceCc: '', address: '' };
}

export function emptyClientInvoiceInfo(): ClientInvoiceInfo {
  return {
    firstPlacementWithClient: '',
    bankHeadquarters: { bankName: '', address: '' },
    apBillingContact: { name: '', address: '', phone: '', email: '' },
    hiringContacts: [
      emptyClientInvoiceContact(),
      emptyClientInvoiceContact(),
      emptyClientInvoiceContact(),
    ],
  };
}

// ── Compensation ─────────────────────────────────────────────────────
// Two completely different shapes depending on contractType.

export type ContractType = 'contingent' | 'retained' | '';

export type FeeBasis = 'base_only' | 'base_plus_bonus' | '';

// How a contingent fee is calculated:
//   percentage → contractFeePercent % of total compensation (default / legacy)
//   flat       → a fixed dollar amount (flatAmount)
//   hourly     → hourlyRate × hours
export type FeeType = 'percentage' | 'flat' | 'hourly';

export interface ContingentFee {
  feeBasis:           FeeBasis;
  // Optional so existing stored invoices (which predate this field) keep
  // working — absent is treated as 'percentage'.
  feeType?:           FeeType;
  contractFeePercent: number;  // e.g. 25, 30, 33 (percentage fees)
  baseSalary:         number;
  year1Bonus:         number;
  totalCompensation:  number;  // computed = base + (bonus if base_plus_bonus)
  flatAmount?:        number;  // used when feeType === 'flat'
  hourlyRate?:        number;  // used when feeType === 'hourly'
  hours?:             number;  // used when feeType === 'hourly'
  invoiceAmount:      number;  // computed per feeType
}

export type RetainedPaymentNumber = 1 | 2 | 3 | null;

export interface RetainedFee {
  totalRetainedFee:    number;
  payment1:            number;  // Start
  payment2:            number;  // Milestone / time-based
  payment3:            number;  // Placement
  thisInvoicePayment:  RetainedPaymentNumber;
  invoiceAmount:       number;  // = payment{thisInvoicePayment}
}

// ── The full placement invoice ───────────────────────────────────────

export interface PlacementInvoice {
  // Identity / metadata
  id:           string;     // Unique ID (OneDrive file ID or generated)
  fileName:     string;
  fileId?:      string;     // OneDrive file ID
  uploadedAt?:  string;

  // Status — workflow lifecycle
  // draft → submitted → under_review → approved (or returned)
  status:       'draft' | 'submitted' | 'under_review' | 'approved' | 'returned' | 'pending';
  approvedAt?:  string;
  approvedBy?:  string;

  // Section 1 — Recruiters
  recruiters: Recruiter[];

  // Section 2 — Client / Bank
  institutionName:  string;
  firstTimeClient:  boolean;
  bankHoldingName:  string;          // only relevant if firstTimeClient
  headquarters:     HeadquartersInfo; // only relevant if firstTimeClient
  apContact:        APContact;
  hiringOfficials:  HiringOfficial[];

  // Section 3 — Candidate
  candidateFullName:     string;
  previousInstitution:   string;
  previousPosition:      string;
  outOfBuildingDate:     string;   // ISO YYYY-MM-DD or empty
  officialStartDate:     string;   // ISO YYYY-MM-DD or empty
  newPosition:           string;
  bankLocationMarket:    string;   // "City, State"
  specificBranchLocation: string;

  // Section 4 — Compensation
  contractType: ContractType;
  contingent:   ContingentFee;
  retained:     RetainedFee;

  // Section 5 — Notes
  notes: string;

  // Client Invoice Information — manually entered by the user (optional).
  // Supplemental only; not used by invoice generation or the tracker.
  clientInvoiceInfo?: ClientInvoiceInfo;

  // Raw data for the Raw Data tab / debugging
  raw: string[][];
}

// ── Extraction result ────────────────────────────────────────────────

export interface ExtractionResult {
  invoice:    Partial<PlacementInvoice>;
  confidence: number;             // 0–1; how many required fields were found
  warnings:   string[];           // human-readable issues for the reviewer
}

// ── Recipient list (for the right-side review panel) ─────────────────

export type RecipientRole =
  | 'to_ap'           // The TO field — AP billing contact
  | 'cc_default'      // Jason and Aaron (hard-coded defaults)
  | 'cc_recruiter'    // From the form's Recruiter section
  | 'cc_hiring'       // From the form's Hiring Officials section
  | 'cc_extra';       // Manager-added extras

export interface RecipientEntry {
  email:     string;
  name?:     string;
  role:      RecipientRole;
  removable: boolean;
}

// ── Approval payload sent from review panel to send handler ──────────

export interface ApprovalPayload {
  invoice:        PlacementInvoice;
  toEmail:        string;
  ccEmails:       string[];
  subject:        string;
  htmlBody:       string;
  plainTextBody:  string;
}

// ── Sanity helpers ───────────────────────────────────────────────────

export function emptyInvoice(): PlacementInvoice {
  return {
    id:        '',
    fileName:  '',
    status:    'pending',

    recruiters: [],

    institutionName:  '',
    firstTimeClient:  false,
    bankHoldingName:  '',
    headquarters:     { mailingAddress: '', cityStateZip: '', phone: '' },
    apContact:        { name: '', location: '', email: '', phone: '' },
    hiringOfficials:  [],

    candidateFullName:     '',
    previousInstitution:   '',
    previousPosition:      '',
    outOfBuildingDate:     '',
    officialStartDate:     '',
    newPosition:           '',
    bankLocationMarket:    '',
    specificBranchLocation: '',

    contractType: '',
    contingent: {
      feeBasis:           '',
      contractFeePercent: 0,
      baseSalary:         0,
      year1Bonus:         0,
      totalCompensation:  0,
      invoiceAmount:      0,
    },
    retained: {
      totalRetainedFee:   0,
      payment1:           0,
      payment2:           0,
      payment3:           0,
      thisInvoicePayment: null,
      invoiceAmount:      0,
    },

    notes: '',
    clientInvoiceInfo: emptyClientInvoiceInfo(),
    raw:   [],
  };
}

// ── Bank contact directory ─────────────────────────────────────────────
// Persists Bank HQ / AP-billing / hiring-official contact info per
// institution across placements, keyed off the SAME shape as the manually
// editable "Client Invoice Information" section (ClientInvoiceInfo) — that
// is the data that actually drives the sent email, so this is what needs
// to be recognized and offered back on the next placement for that bank.
//
// Not tied to the legacy extracted headquarters/apContact/hiringOfficials
// fields on PlacementInvoice — those are populated by the extractor/Loxo
// mapper but aren't rendered or used to build the email; clientInvoiceInfo
// is the real, user-facing, user-edited source of truth.

export interface BankRecordSnapshot {
  bankHeadquarters: ClientInvoiceInfo['bankHeadquarters'];
  apBillingContact: ClientInvoiceInfo['apBillingContact'];
  hiringContacts:   ClientInvoiceContact[];  // up to 3, mirrors the form
  recordedAt:       string;   // ISO timestamp
  fromInvoiceId:    string;   // which invoice/candidate this snapshot came from
  fromCandidate:    string;   // human-readable label for the history list
}

// The full directory entry for one institution: the latest known-good
// contact info (current), plus every prior version (history, newest first).
export interface BankRecord {
  institutionName: string;             // display name, as most recently seen
  institutionKey:  string;             // normalized lookup key (lowercase, trimmed)
  current:         BankRecordSnapshot;
  history:         BankRecordSnapshot[];
}

// ── Extended workflow status ──────────────────────────────────────────
// draft → submitted → under_review → approved
export type InvoiceStatus = 'draft' | 'submitted' | 'under_review' | 'approved' | 'returned';

// ── Recruiter commission ─────────────────────────────────────────────
export interface RecruiterCommission {
  recruiterName: string;
  commissionPercent: number; // e.g. 50, 60, 70
}

// ── Notification record ───────────────────────────────────────────────
export interface InvoiceNotification {
  invoiceId: string;
  submittedBy: string;
  submittedAt: string;
  candidateName: string;
  institutionName: string;
  fileName: string;
}