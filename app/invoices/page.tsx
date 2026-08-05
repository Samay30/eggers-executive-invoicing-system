'use client';

// app/invoices/page.tsx
// Submitters (Aaron/Jason): upload or pick Loxo placement → review → submit
// Approver (Adrian): review → approve and send

import { useState, useEffect, useRef, useCallback, useMemo } from 'react';
import type { RefObject } from 'react';
import * as XLSX from 'xlsx';
import { PlacementInvoice, RecruiterCommission, emptyInvoice, ClientInvoiceInfo, ClientInvoiceContact, emptyClientInvoiceInfo, YesNo, BankRecord } from '@/lib/types';
import { OneDriveFile } from '@/lib/graph';
import { extractFromWorkbook } from '@/lib/extractor';
import {
  buildEmail,
  buildRecipientList,
  splitToCc,
  formatCurrency,
  formatDate,
  getInvoiceAmount,
  getContingentBreakdown,
} from '@/lib/emailBuilder';
import { generateId } from '@/lib/utils';
import { loadInvoices, saveInvoices, loadDeletedOneDrive, saveDeletedOneDrive, DeletedOneDriveEntry } from '@/lib/storage';
import { LogEntry, buildLogEntry, indexByFileId } from '@/lib/log';
import { useAuth, AuthLoadingScreen } from '@/hooks/useAuth';
import Toast from '@/components/ui/Toast';
import Modal from '@/components/ui/Modal';

// ── Types ─────────────────────────────────────────────────────────────

// A draft saved to OneDrive via webhook (new placements auto-pushed in)
interface LoxoDraft {
  id:                string;
  placementId:       number;
  status:            'pending' | 'submitted' | 'approved';
  createdAt:         string;
  candidateFullName: string;
  institutionName:   string;
  recruiter:         string;
  officialStartDate: string;
  invoiceAmount:     number;
  invoiceData:       Partial<PlacementInvoice>;
  // Soft-delete: item is hidden from the main lists and shown in the
  // sidebar's collapsed "Deleted" section instead.
  deleted?:       boolean;
  deletedAt?:     string;
  deletedReason?: 'user' | 'loxo_removed' | 'not_hired';
}

// Placements must be at least this old before the portal surfaces them.
// Override per environment with NEXT_PUBLIC_PLACEMENT_MIN_AGE_DAYS
// (set to 0 in .env.local while testing fresh placements; unset = 7).
// Placements must be at least this old before the portal surfaces them in
// the active "Loxo Placements" list. Default 0 = show in real time as soon
// as they're made. Set NEXT_PUBLIC_PLACEMENT_MIN_AGE_DAYS to a positive
// number to re-introduce a settling delay if accidental stage moves become
// a problem.
const MIN_PLACEMENT_AGE_DAYS = (() => {
  const v = Number(process.env.NEXT_PUBLIC_PLACEMENT_MIN_AGE_DAYS);
  return Number.isFinite(v) && v >= 0 ? v : 0;
})();
function isAgedEnough(iso?: string): boolean {
  if (!iso) return true;
  return Date.now() - new Date(iso).getTime() >= MIN_PLACEMENT_AGE_DAYS * 24 * 60 * 60 * 1000;
}

// ── Loxo Placements tracking window ───────────────────────────────────
// The active "Loxo Placements" list tracks new placements made in the last
// 24 hours. A captured placement then stays in the list until its invoice
// is approved (even once it ages past 24h) — at which point it drops out of
// the active list and shows under Historical Data instead. Override the
// window with NEXT_PUBLIC_PLACEMENT_ACTIVE_WINDOW_HOURS.
const ACTIVE_WINDOW_HOURS = (() => {
  const v = Number(process.env.NEXT_PUBLIC_PLACEMENT_ACTIVE_WINDOW_HOURS);
  return Number.isFinite(v) && v > 0 ? v : 24;
})();
function isWithinActiveWindow(iso?: string): boolean {
  // No created date → treat as new so a fresh placement is never dropped.
  if (!iso) return true;
  const t = new Date(iso).getTime();
  if (!Number.isFinite(t)) return true;
  return Date.now() - t <= ACTIVE_WINDOW_HOURS * 60 * 60 * 1000;
}

// Case-insensitive search across a placement's candidate, institution, and
// role — used by the search bars in Loxo Placements and Historical Data.
function placementMatches(
  q: string,
  p: { candidateName?: string; institutionName?: string; jobTitle?: string },
): boolean {
  const needle = q.trim().toLowerCase();
  if (!needle) return true;
  return [p.candidateName, p.institutionName, p.jobTitle]
    .some((f) => (f || '').toLowerCase().includes(needle));
}

// What the delete-confirmation modal is acting on
interface DeleteTarget {
  kind:     'upload' | 'onedrive' | 'loxo';
  id:       string;   // invoice id / OneDrive file id / Loxo draft id
  label:    string;
  subtitle: string;
  status:   string;   // draft | pending | submitted | approved
  fileName?: string;  // for onedrive entries
}

// A placement fetched live from Loxo's list endpoint (historical)
interface LoxoPlacementSummary {
  id:              number;
  jobId?:          number;
  personId?:       number;
  candidateName:   string;
  institutionName: string;
  jobTitle:        string;
  startDate:       string;
  salary:          number;
  status:          string;
  createdAt:       string;
  // Current Loxo hired status. 'not_hired' = candidate was removed from the
  // placement / pulled out of the Hired stage → the invoice may not be needed.
  hiredStatus?:    'hired' | 'not_hired' | 'unknown';
  hiredDetail?:    string;
}

// ── Calendar invite (Outlook) ─────────────────────────────────────────
// On approval, the server emails a meeting request (ICS, method=REQUEST)
// to Jason's Outlook for the candidate's official start date.
// See app/api/email/calendar-invite/route.ts.
const COMMISSION_OPTIONS = [10, 20, 25, 30, 33, 35, 40, 45, 50, 55, 60, 65, 70, 75, 80, 85, 90, 100];

// Year shown in the read-only "Historical Data" sidebar section.
const HISTORICAL_YEAR = 2026;

// ── Auth gate ─────────────────────────────────────────────────────────
export default function InvoicesPage() {
  const auth = useAuth();
  if (auth.checking) return <AuthLoadingScreen />;
  if (!auth.authenticated) return null;
  return (
    <InvoicesContent
      userRole={auth.role || 'submitter'}
      userName={auth.name || auth.username || ''}
      userUsername={auth.username || ''}
    />
  );
}

// ── Status badge ──────────────────────────────────────────────────────
function StatusBadge({ status }: { status: string }) {
  const map: Record<string, { label: string; bg: string; color: string }> = {
    draft:        { label: 'Draft',        bg: 'var(--bg)',       color: 'var(--gray-dk)' },
    submitted:    { label: 'Submitted',    bg: '#FFF3E0',         color: '#E65100' },
    under_review: { label: 'Under Review', bg: '#E3F2FD',         color: '#1565C0' },
    approved:     { label: 'Approved',     bg: 'var(--green-lt)', color: 'var(--green)' },
    returned:     { label: 'Returned',     bg: 'var(--red-lt)',   color: 'var(--red)' },
    pending:      { label: 'Pending',      bg: '#FFF8E1',         color: '#F57F17' },
  };
  const s = map[status] || map.draft;
  return (
    <span className="text-[10px] font-bold px-[6px] py-[2px] rounded-full"
      style={{ background: s.bg, color: s.color }}>
      {s.label}
    </span>
  );
}

// ── Commission editor ─────────────────────────────────────────────────
function CommissionEditor({ recruiters, commissions, onChange, readOnly, invoiceAmount = 0 }: {
  recruiters: { name: string }[];
  commissions: RecruiterCommission[];
  onChange: (c: RecruiterCommission[]) => void;
  readOnly?: boolean;
  invoiceAmount?: number;
}) {
  if (recruiters.length === 0) return null;
  function updateCommission(idx: number, pct: number) {
    const updated = [...commissions];
    updated[idx] = { ...updated[idx], commissionPercent: pct };
    onChange(updated);
  }
  return (
    <div className="mb-4">
      <div className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray)] mb-2">
        Recruiter Commission %
      </div>
      <div className="space-y-2">
        {commissions.map((c, idx) => (
          <div key={idx} className="flex items-center gap-2">
            <div className="flex-1 text-[12px] text-[var(--text)] truncate">{c.recruiterName}</div>
            {invoiceAmount > 0 && (
              <div className="text-[11px] text-[var(--gray)] whitespace-nowrap">
                {formatCurrency(Math.round(invoiceAmount * (c.commissionPercent / 100)))}
              </div>
            )}
            {readOnly ? (
              <div className="text-[13px] font-semibold text-[var(--blue)]">{c.commissionPercent}%</div>
            ) : (
              <select value={c.commissionPercent}
                onChange={(e) => updateCommission(idx, Number(e.target.value))}
                className="text-[12px] border border-[var(--border)] rounded-md px-2 py-[4px] bg-white text-[var(--text)] outline-none"
                style={{ minWidth: 70 }}>
                {COMMISSION_OPTIONS.map((opt) => <option key={opt} value={opt}>{opt}%</option>)}
              </select>
            )}
          </div>
        ))}
      </div>
      {!readOnly && commissions.length > 1 && (
        <div className="text-[10px] text-[var(--gray)] mt-1">
          Total: {commissions.reduce((s, c) => s + c.commissionPercent, 0)}%
          {invoiceAmount > 0 && (
            <span> — {formatCurrency(commissions.reduce((s, c) => s + Math.round(invoiceAmount * (c.commissionPercent / 100)), 0))}</span>
          )}
          {commissions.reduce((s, c) => s + c.commissionPercent, 0) !== 100 && (
            <span className="text-[var(--amber)] ml-1">(should sum to 100%)</span>
          )}
        </div>
      )}
    </div>
  );
}

// ── Compensation editor ───────────────────────────────────────────────
// Structured inputs for the invoice math (salary × fee% → total).
// Editing these updates the email preview, the invoice total, and the
// commission split together — unlike free-text preview edits, which
// can't be read back into the numbers.
function CompensationEditor({ invoice, onChange, readOnly }: {
  invoice: PlacementInvoice;
  onChange: (inv: PlacementInvoice) => void;
  readOnly?: boolean;
}) {
  const type = invoice.contractType || 'contingent';
  const feeType = invoice.contingent.feeType || 'percentage';

  function setContingent(field: string, value: number | string) {
    onChange({
      ...invoice,
      contractType: 'contingent',
      contingent: { ...invoice.contingent, [field]: value },
    });
  }
  function setRetained(field: string, value: number | null) {
    onChange({
      ...invoice,
      contractType: 'retained',
      retained: { ...invoice.retained, [field]: value },
    });
  }
  const num = (v: string) => { const n = Number(v); return Number.isFinite(n) && n >= 0 ? n : 0; };

  const inputCls = "w-full border border-[var(--border)] rounded-md px-2 py-[4px] text-[12px] text-right bg-white text-[var(--text)] outline-none focus:border-[var(--blue)] disabled:bg-[var(--bg)] disabled:text-[var(--gray-dk)]";
  const labelCls = "text-[11px] text-[var(--gray-dk)] whitespace-nowrap";

  return (
    <div className="mb-4">
      <div className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray)] mb-2">
        Compensation &amp; Fee
      </div>
      <div className="space-y-2">
        <div className="flex items-center gap-2">
          <div className={`${labelCls} flex-1`}>Contract Type</div>
          <select value={type} disabled={readOnly}
            onChange={(e) => onChange({ ...invoice, contractType: e.target.value as any })}
            className="text-[12px] border border-[var(--border)] rounded-md px-2 py-[4px] bg-white text-[var(--text)] outline-none disabled:bg-[var(--bg)]">
            <option value="contingent">Contingent</option>
            <option value="retained">Retained</option>
          </select>
        </div>

        {type === 'contingent' ? (
          <>
            <div className="flex items-center gap-2">
              <div className={`${labelCls} flex-1`}>Base Salary ($)</div>
              <input type="number" min="0" step="1000" disabled={readOnly}
                value={Number(invoice.contingent.baseSalary) || ''}
                onChange={(e) => setContingent('baseSalary', num(e.target.value))}
                className={inputCls} style={{ maxWidth: 110 }} placeholder="0" />
            </div>
            <div className="flex items-center gap-2">
              <div className={`${labelCls} flex-1`}>Fee Type</div>
              <select value={feeType} disabled={readOnly}
                onChange={(e) => setContingent('feeType', e.target.value)}
                className="text-[12px] border border-[var(--border)] rounded-md px-2 py-[4px] bg-white text-[var(--text)] outline-none disabled:bg-[var(--bg)]">
                <option value="percentage">Percentage</option>
                <option value="flat">Flat</option>
                <option value="hourly">Hourly</option>
              </select>
            </div>

            {feeType === 'percentage' && (
              <>
                <div className="flex items-center gap-2">
                  <div className={`${labelCls} flex-1`}>Fee Basis</div>
                  <select value={invoice.contingent.feeBasis || 'base_only'} disabled={readOnly}
                    onChange={(e) => setContingent('feeBasis', e.target.value)}
                    className="text-[12px] border border-[var(--border)] rounded-md px-2 py-[4px] bg-white text-[var(--text)] outline-none disabled:bg-[var(--bg)]">
                    <option value="base_only">Base Only</option>
                    <option value="base_plus_bonus">Base + Bonus</option>
                  </select>
                </div>
                {invoice.contingent.feeBasis === 'base_plus_bonus' && (
                  <div className="flex items-center gap-2">
                    <div className={`${labelCls} flex-1`}>Year 1 Bonus ($)</div>
                    <input type="number" min="0" step="1000" disabled={readOnly}
                      value={Number(invoice.contingent.year1Bonus) || ''}
                      onChange={(e) => setContingent('year1Bonus', num(e.target.value))}
                      className={inputCls} style={{ maxWidth: 110 }} placeholder="0" />
                  </div>
                )}
                <div className="flex items-center gap-2">
                  <div className={`${labelCls} flex-1`}>Contract Fee %</div>
                  <input type="number" min="0" max="100" step="0.5" disabled={readOnly}
                    value={invoice.contingent.contractFeePercent || ''}
                    onChange={(e) => setContingent('contractFeePercent', num(e.target.value))}
                    className={inputCls} style={{ maxWidth: 70 }} placeholder="0" />
                </div>
              </>
            )}

            {feeType === 'flat' && (
              <div className="flex items-center gap-2">
                <div className={`${labelCls} flex-1`}>Flat Fee ($)</div>
                <input type="number" min="0" step="500" disabled={readOnly}
                  value={Number(invoice.contingent.flatAmount ?? invoice.contingent.invoiceAmount) || ''}
                  onChange={(e) => setContingent('flatAmount', num(e.target.value))}
                  className={inputCls} style={{ maxWidth: 110 }} placeholder="0" />
              </div>
            )}

            {feeType === 'hourly' && (
              <>
                <div className="flex items-center gap-2">
                  <div className={`${labelCls} flex-1`}>Hourly Rate ($)</div>
                  <input type="number" min="0" step="5" disabled={readOnly}
                    value={Number(invoice.contingent.hourlyRate) || ''}
                    onChange={(e) => setContingent('hourlyRate', num(e.target.value))}
                    className={inputCls} style={{ maxWidth: 90 }} placeholder="0" />
                </div>
                <div className="flex items-center gap-2">
                  <div className={`${labelCls} flex-1`}>Hours</div>
                  <input type="number" min="0" step="1" disabled={readOnly}
                    value={Number(invoice.contingent.hours) || ''}
                    onChange={(e) => setContingent('hours', num(e.target.value))}
                    className={inputCls} style={{ maxWidth: 90 }} placeholder="0" />
                </div>
              </>
            )}
          </>
        ) : (
          <>
            {([1, 2, 3] as const).map((n) => (
              <div key={n} className="flex items-center gap-2">
                <div className={`${labelCls} flex-1`}>Payment {n} ($)</div>
                <input type="number" min="0" step="1000" disabled={readOnly}
                  value={Number((invoice.retained as any)[`payment${n}`]) || ''}
                  onChange={(e) => setRetained(`payment${n}`, num(e.target.value))}
                  className={inputCls} style={{ maxWidth: 110 }} placeholder="0" />
              </div>
            ))}
            <div className="flex items-center gap-2">
              <div className={`${labelCls} flex-1`}>This Invoice</div>
              <select value={invoice.retained.thisInvoicePayment ?? ''} disabled={readOnly}
                onChange={(e) => setRetained('thisInvoicePayment', e.target.value ? (Number(e.target.value) as any) : null)}
                className="text-[12px] border border-[var(--border)] rounded-md px-2 py-[4px] bg-white text-[var(--text)] outline-none disabled:bg-[var(--bg)]">
                <option value="">—</option>
                <option value="1">Payment 1</option>
                <option value="2">Payment 2</option>
                <option value="3">Payment 3</option>
              </select>
            </div>
          </>
        )}

        <div className="text-[10px] text-[var(--gray)] pt-1 border-t border-[var(--border)]">
          Invoice total: <strong className="text-[var(--text)]">{formatCurrency(getInvoiceAmount(invoice))}</strong>
          {type === 'contingent' && (
            feeType === 'flat'
              ? <span> (flat fee)</span>
              : feeType === 'hourly'
                ? <span> ({formatCurrency(Number(invoice.contingent.hourlyRate) || 0)}/hr × {Number(invoice.contingent.hours) || 0} hrs)</span>
                : <span> ({formatCurrency(getContingentBreakdown(invoice).totalCompensation)} × {invoice.contingent.contractFeePercent || 0}%)</span>
          )}
        </div>
      </div>
    </div>
  );
}

// ── Main content ──────────────────────────────────────────────────────
function InvoicesContent({ userRole, userName, userUsername }: {
  userRole: string; userName: string; userUsername: string;
}) {
  const isApprover  = userRole === 'approver';
  const isSubmitter = userRole === 'submitter';

  const [invoices, setInvoices]           = useState<PlacementInvoice[]>([]);
  const [activeInvoice, setActiveInvoice] = useState<PlacementInvoice | null>(null);
  const [activeId, setActiveId]           = useState<string>('');
  const [commissions, setCommissions]     = useState<RecruiterCommission[]>([]);
  const [editableHtml, setEditableHtml]   = useState<string>('');
  const [isEditingPreview, setIsEditingPreview] = useState(false);
  const userHasEdited = useRef(false);
  // Live handle on the contentEditable preview node. Submit and send read
  // straight off it so an edit that's still in progress (the user typed in the
  // preview but never pressed "Done editing") is captured instead of dropped.
  const previewEditorRef = useRef<HTMLDivElement>(null);

  // OneDrive
  const [oneDriveFiles, setOneDriveFiles]       = useState<OneDriveFile[]>([]);
  const [oneDriveLoading, setOneDriveLoading]   = useState(false);
  const [oneDriveError, setOneDriveError]       = useState<string | null>(null);
  const [activeOneDriveId, setActiveOneDriveId] = useState<string | null>(null);
  const [fetchingFile, setFetchingFile]         = useState(false);

  // Loxo webhook drafts (new placements auto-pushed in)
  const [loxoDrafts, setLoxoDrafts]               = useState<LoxoDraft[]>([]);
  const [loxoDraftsLoading, setLoxoDraftsLoading] = useState(false);
  const [activeLoxoId, setActiveLoxoId]           = useState<string | null>(null);

  // Loxo historical placements (fetched from Loxo API on load)
  const [loxoPlacements, setLoxoPlacements]           = useState<LoxoPlacementSummary[]>([]);
  const [loxoPlacementsLoading, setLoxoPlacementsLoading] = useState(false);
  const [loxoPlacementsError, setLoxoPlacementsError]     = useState<string | null>(null);
  const [loxoScrollId, setLoxoScrollId]             = useState<string | null>(null);
  const [loxoTotal, setLoxoTotal]                   = useState(0);
  const [activeLoxoPlacementId, setActiveLoxoPlacementId] = useState<number | null>(null);
  const [loxoHiddenCount, setLoxoHiddenCount] = useState(0);
  const [loadingLoxoDetail, setLoadingLoxoDetail]   = useState(false);

  // Historical Data — read-only snapshot of all 2026 placements (lazy-loaded)
  const [historicalPlacements, setHistoricalPlacements] = useState<LoxoPlacementSummary[]>([]);
  const [historicalLoading, setHistoricalLoading]       = useState(false);
  const [historicalError, setHistoricalError]           = useState<string | null>(null);
  const [historicalLoaded, setHistoricalLoaded]         = useState(false);
  // Track which placement IDs already have a saved draft (to show status)
  const draftsByPlacementId = useMemo(() => {
    const map = new Map<number, LoxoDraft>();
    loxoDrafts.forEach((d) => map.set(d.placementId, d));
    return map;
  }, [loxoDrafts]);

  const [logEntries, setLogEntries] = useState<LogEntry[]>([]);
  const logByFileId = useMemo(() => indexByFileId(logEntries), [logEntries]);

  // Deleted items (soft-delete)
  const [deletedOneDrive, setDeletedOneDrive] = useState<DeletedOneDriveEntry[]>([]);
  const [deleteTarget, setDeleteTarget]       = useState<DeleteTarget | null>(null);
  // Placement ids already verified to still exist in Loxo this session, so
  // the periodic re-check doesn't re-hit the verify endpoint for valid drafts
  // that are simply older than the 30-day live window.
  const verifiedExistingIds = useRef<Set<number>>(new Set());

  const [sending, setSending]       = useState(false);
  const [submitting, setSubmitting] = useState(false);
  const [modalOpen, setModalOpen]   = useState(false);
  // Approver can re-send an already-approved invoice (e.g. wrong info was sent
  // the first time). Turning this on also re-opens the editors for a fix.
  const [resendMode, setResendMode] = useState(false);
  const [submitModalOpen, setSubmitModalOpen] = useState(false);
  const [extraCc, setExtraCc]       = useState('');
  // Recipients (TO + CC) Adrian has chosen to remove for this send.
  const [excludedRecipients, setExcludedRecipients] = useState<string[]>([]);
  // Placement follow-ups: Adrian thank-you (+10d) + Adrian placement
  // follow-up (+100d). Opt-in (default on); only fires with a start date.
  const [scheduleFollowUps, setScheduleFollowUps] = useState(true);
  const [toast, setToast]           = useState<{ message: string; type?: 'success' | 'error' } | null>(null);

  const showToast = useCallback((message: string, type?: 'success' | 'error') => {
    setToast({ message, type });
    setTimeout(() => setToast(null), 3500);
  }, []);

  const fileInputRef = useRef<HTMLInputElement>(null);
  // Deep-link (?placement=<id>) from Adrian's "new placement" email — handled once.
  const deepLinkHandled = useRef(false);

  // ── Persist local invoices ────────────────────────────────────────
  const [hydrated, setHydrated] = useState(false);
  useEffect(() => {
    const persisted = loadInvoices();
    if (persisted.length > 0) {
      setInvoices(persisted);
      const firstVisible = persisted.find((i) => !(i as any).deleted);
      if (firstVisible) {
        setActiveId(firstVisible.id);
        setActiveInvoice(firstVisible);
      }
    }
    setDeletedOneDrive(loadDeletedOneDrive());
    setHydrated(true);
  }, []);
  useEffect(() => { if (hydrated) saveInvoices(invoices); }, [invoices, hydrated]);
  useEffect(() => { if (hydrated) saveDeletedOneDrive(deletedOneDrive); }, [deletedOneDrive, hydrated]);

  // ── Sync commissions when active invoice changes ──────────────────
  useEffect(() => {
    setResendMode(false); // leave resend mode when switching invoices
    if ((activeInvoice as any)?.overrideHtml) {
      userHasEdited.current = true;
      setEditableHtml((activeInvoice as any).overrideHtml);
    } else {
      userHasEdited.current = false;
    }
    if (!activeInvoice) { setCommissions([]); return; }
    const existing = (activeInvoice as any).commissions as RecruiterCommission[] | undefined;
    if (existing && existing.length > 0) {
      setCommissions(existing);
    } else {
      setCommissions(
        activeInvoice.recruiters.map((r) => ({
          recruiterName: r.name || r.email,
          commissionPercent: activeInvoice.recruiters.length === 1
            ? 100
            : Math.floor(100 / activeInvoice.recruiters.length),
        }))
      );
    }
  }, [activeInvoice?.id]);

  // ── Email preview ─────────────────────────────────────────────────
  const email = useMemo(() => {
    if (!activeInvoice) return null;
    return buildEmail(activeInvoice, commissions.length > 0 ? commissions : undefined);
  }, [activeInvoice, commissions]);

  useEffect(() => {
    if (email && !isEditingPreview && !userHasEdited.current) {
      setEditableHtml(email.htmlBody);
    }
  }, [email?.htmlBody, isEditingPreview]);

  // Returns the HTML that is on screen in the preview right now, committing any
  // in-progress contentEditable changes first. This is the single source of
  // truth for what gets emailed: what the preview shows is what goes out.
  // Called by both submit and approve-and-send.
  const flushPreviewEdits = useCallback((): string => {
    const node = previewEditorRef.current;
    if (isEditingPreview && node) {
      const pending = node.innerHTML;
      if (pending && pending.trim()) {
        userHasEdited.current = true;
        setEditableHtml(pending);
        setIsEditingPreview(false);
        return pending;
      }
    }
    return editableHtml;
  }, [isEditingPreview, editableHtml]);

  // ── Data loading ──────────────────────────────────────────────────
  const loadOneDriveFiles = useCallback(async () => {
    setOneDriveLoading(true); setOneDriveError(null);
    try {
      const res = await fetch('/api/onedrive/list', { cache: 'no-store' });
      if (!res.ok) { const e = await res.json().catch(() => ({})); throw new Error(e.error || `Failed (${res.status})`); }
      const data = await res.json();
      setOneDriveFiles(Array.isArray(data.files) ? data.files : []);
    } catch (err) {
      setOneDriveError(err instanceof Error ? err.message : 'Unknown error');
      setOneDriveFiles([]);
    } finally { setOneDriveLoading(false); }
  }, []);

  const loadLoxoDrafts = useCallback(async () => {
    setLoxoDraftsLoading(true);
    try {
      const res = await fetch('/api/loxo/drafts', { cache: 'no-store' });
      if (!res.ok) return;
      const data = await res.json();
      if (Array.isArray(data.drafts)) setLoxoDrafts(data.drafts);
    } catch { /* silently ignore */ }
    finally { setLoxoDraftsLoading(false); }
  }, []);

  // Fetch placements from Loxo — last 30 days, cursor-based pagination.
  // page/per_page cause a 422; scroll_id is the correct pagination param.
  const loadLoxoPlacements = useCallback(async (scrollId: string | null = null) => {
    setLoxoPlacementsLoading(true); setLoxoPlacementsError(null);
    try {
      const qs = (scrollId ? `?scroll_id=${encodeURIComponent(scrollId)}&` : '?')
        + `days=30&minAgeDays=${MIN_PLACEMENT_AGE_DAYS}`;
      const res = await fetch(`/api/loxo/placements${qs}`, { cache: 'no-store' });
      if (!res.ok) {
        const e = await res.json().catch(() => ({}));
        throw new Error(e.error || `Failed (${res.status})`);
      }
      const data = await res.json();
      if (Array.isArray(data.placements)) {
        setLoxoPlacements((prev) =>
          scrollId === null ? data.placements : [...prev, ...data.placements]
        );
        setLoxoTotal(data.total ?? data.placements.length);
        if (scrollId === null) setLoxoHiddenCount(data.hiddenCount ?? 0);
        else if (data.hiddenCount) setLoxoHiddenCount((prev) => prev + data.hiddenCount);
        setLoxoScrollId(data.scrollId ?? null);
      }
    } catch (err) {
      setLoxoPlacementsError(err instanceof Error ? err.message : 'Could not load Loxo placements');
    } finally { setLoxoPlacementsLoading(false); }
  }, []);

  // Load the read-only historical snapshot of all placements for the year.
  // Lazy: only runs the first time the user expands the Historical Data section.
  const loadHistorical = useCallback(async () => {
    setHistoricalLoading(true); setHistoricalError(null);
    try {
      const res = await fetch(`/api/loxo/historical?year=${HISTORICAL_YEAR}`, { cache: 'no-store' });
      if (!res.ok) {
        const e = await res.json().catch(() => ({}));
        throw new Error(e.error || `Failed (${res.status})`);
      }
      const data = await res.json();
      setHistoricalPlacements(Array.isArray(data.placements) ? data.placements : []);
      setHistoricalLoaded(true);
    } catch (err) {
      setHistoricalError(err instanceof Error ? err.message : 'Could not load historical placements');
    } finally { setHistoricalLoading(false); }
  }, []);

  const loadLog = useCallback(async () => {
    try {
      const res = await fetch('/api/log', { cache: 'no-store' });
      if (!res.ok) return;
      const data = await res.json();
      if (Array.isArray(data.entries)) setLogEntries(data.entries);
    } catch { /* ignore */ }
  }, []);

  useEffect(() => {
    loadOneDriveFiles();
    loadLoxoDrafts();
    loadLoxoPlacements(null);
    loadLog();
  }, [loadOneDriveFiles, loadLoxoDrafts, loadLoxoPlacements, loadLog]);

  // ── Detect placements removed / no-longer-hired in Loxo ───────────
  // Two signals, both meaning "this candidate is no longer placed, so the
  // invoice probably doesn't need approving":
  //   1. The live list now reports the placement as hiredStatus 'not_hired'
  //      (candidate was pulled out of the Hired stage / off the pipeline).
  //   2. A draft's placement is gone from Loxo entirely (404) — verified
  //      individually so the 30-day window can't cause a false positive.
  // Flagged drafts are soft-deleted (moved to the Deleted section) and the
  // user is told the invoice may no longer be needed. Runs after every load
  // and on a timer, so removals show up in near real time.
  const syncLoxoRemovals = useCallback(async () => {
    if (loxoDraftsLoading || loxoPlacementsLoading) return;
    // If the live list failed to load entirely, don't guess.
    if (loxoPlacements.length === 0 && loxoPlacementsError) return;

    const liveById = new Map(loxoPlacements.map((p) => [p.id, p]));
    const now      = new Date().toISOString();

    // ── Re-hire: bring back candidates who are hired again in Loxo ────
    // If a draft we AUTO-removed (not_hired / loxo_removed) now matches a live
    // placement that is no longer not-hired, un-delete it so it returns to the
    // active Loxo Placements list and refetches in real time. User-deleted
    // drafts (reason 'user') are left alone — only the user restores those.
    const toRestore = loxoDrafts.filter((d) => {
      if (!d.deleted) return false;
      if (d.deletedReason !== 'not_hired' && d.deletedReason !== 'loxo_removed') return false;
      const live = liveById.get(d.placementId);
      return !!live && live.hiredStatus !== 'not_hired';
    });
    if (toRestore.length > 0) {
      for (const d of toRestore) {
        // A re-placed candidate needs a fresh invoice, so an already-approved
        // (sent) draft is reset to 'pending' — this is what moves it out of
        // Historical, back into Loxo Placements, and flips the check from
        // green (sent) to yellow (pending). pending/submitted are unchanged.
        const status = d.status === 'approved' ? 'pending' : d.status;
        fetch('/api/loxo/drafts', {
          method: 'PUT', headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ id: d.id, updates: { deleted: false, deletedAt: null, deletedReason: null, status } }),
        }).catch(console.warn);
      }
      const restoreIds = new Set(toRestore.map((d) => d.id));
      setLoxoDrafts((prev) => prev.map((d) =>
        restoreIds.has(d.id)
          ? { ...d, deleted: false, deletedAt: undefined, deletedReason: undefined, status: d.status === 'approved' ? 'pending' : d.status }
          : d
      ));
      const n = toRestore.length;
      showToast(
        `${n} candidate${n === 1 ? '' : 's'} hired again in Loxo — restored to Loxo Placements`,
        'success'
      );
    }

    // ── Re-hire via verification: a candidate we auto-removed may be RE-PLACED
    // later. If the re-placement sits outside the live 30-day fetch, the
    // live-list check above can't see it, so we re-verify those auto-removed
    // drafts directly against Loxo. Any that Loxo now reports as a valid
    // (hired) placement are un-deleted and returned to Loxo Placements (the
    // orphan-active merge then surfaces them even while outside the fetch
    // window). User-deleted drafts (reason 'user') are left alone.
    const deletedToRecheck = loxoDrafts
      .filter((d) =>
        d.deleted &&
        (d.deletedReason === 'not_hired' || d.deletedReason === 'loxo_removed') &&
        !liveById.has(d.placementId))
      .map((d) => d.placementId);

    if (deletedToRecheck.length > 0) {
      try {
        const ids = Array.from(new Set(deletedToRecheck)).slice(0, 50).join(',');
        const res = await fetch(`/api/loxo/verify?ids=${encodeURIComponent(ids)}`, { cache: 'no-store' });
        if (res.ok) {
          const data = await res.json();
          const rehired = new Set<number>(Array.isArray(data.existing) ? data.existing : []);
          const stillGone = new Set<number>([
            ...((Array.isArray(data.removed)  ? data.removed  : []) as number[]),
            ...((Array.isArray(data.notHired) ? data.notHired : []) as number[]),
          ]);
          const rehireDraftIds = loxoDrafts
            .filter((d) => d.deleted && rehired.has(d.placementId) && !stillGone.has(d.placementId))
            .map((d) => d.id);
          if (rehireDraftIds.length > 0) {
            const set = new Set(rehireDraftIds);
            const byDraftId = new Map(loxoDrafts.map((d) => [d.id, d] as const));
            for (const id of rehireDraftIds) {
              // Re-placed → reset an approved (sent) draft to pending so it
              // returns to Loxo Placements with a yellow pending check.
              const prior = byDraftId.get(id);
              const status = prior?.status === 'approved' ? 'pending' : prior?.status;
              fetch('/api/loxo/drafts', {
                method: 'PUT', headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ id, updates: { deleted: false, deletedAt: null, deletedReason: null, ...(status ? { status } : {}) } }),
              }).catch(console.warn);
            }
            // Don't let the "missing draft" verifier below re-flag what we just
            // confirmed is hired again.
            for (const pid of rehired) verifiedExistingIds.current.add(pid);
            setLoxoDrafts((prev) => prev.map((d) =>
              set.has(d.id)
                ? { ...d, deleted: false, deletedAt: undefined, deletedReason: undefined, status: d.status === 'approved' ? 'pending' : d.status }
                : d
            ));
            const n = rehireDraftIds.length;
            showToast(
              `${n} candidate${n === 1 ? '' : 's'} re-placed in Loxo — restored to Loxo Placements`,
              'success'
            );
          }
        }
      } catch { /* re-hire verification is best-effort */ }
    }

    const reasons  = new Map<number, 'loxo_removed' | 'not_hired'>();

    // (1) Live placements that came back explicitly not-hired.
    for (const p of loxoPlacements) {
      if (p.hiredStatus === 'not_hired') reasons.set(p.id, 'not_hired');
    }

    // (2) Active drafts whose placement isn't in the live list — verify the
    //     ones we haven't already confirmed still exist.
    const missing = loxoDrafts
      .filter((d) => !d.deleted
        && !liveById.has(d.placementId)
        && !verifiedExistingIds.current.has(d.placementId))
      .map((d) => d.placementId);

    if (missing.length > 0) {
      try {
        const ids = Array.from(new Set(missing)).join(',');
        const res = await fetch(`/api/loxo/verify?ids=${encodeURIComponent(ids)}`, { cache: 'no-store' });
        if (res.ok) {
          const data = await res.json();
          for (const id of (Array.isArray(data.removed)  ? data.removed  : [])) reasons.set(id, 'loxo_removed');
          for (const id of (Array.isArray(data.notHired) ? data.notHired : [])) {
            if (!reasons.has(id)) reasons.set(id, 'not_hired');
          }
          // Remember the still-valid ones so we don't re-verify them each poll.
          for (const id of (Array.isArray(data.existing) ? data.existing : [])) {
            verifiedExistingIds.current.add(id);
          }
        }
      } catch { /* verification is best-effort */ }
    }

    if (reasons.size === 0) return;

    // Soft-delete any active draft whose placement got flagged.
    const toFlag = loxoDrafts.filter((d) => !d.deleted && reasons.has(d.placementId));
    if (toFlag.length === 0) return;

    for (const d of toFlag) {
      const reason = reasons.get(d.placementId)!;
      fetch('/api/loxo/drafts', {
        method: 'PUT', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ id: d.id, updates: { deleted: true, deletedAt: now, deletedReason: reason } }),
      }).catch(console.warn);
    }
    setLoxoDrafts((prev) => prev.map((d) =>
      !d.deleted && reasons.has(d.placementId)
        ? { ...d, deleted: true, deletedAt: now, deletedReason: reasons.get(d.placementId)! }
        : d
    ));

    const n = toFlag.length;
    showToast(
      `${n} placement${n === 1 ? '' : 's'} no longer hired in Loxo — moved to Deleted; ` +
      `${n === 1 ? 'this invoice' : 'these invoices'} may not need approval`,
      'success'
    );
  }, [loxoDrafts, loxoPlacements, loxoDraftsLoading, loxoPlacementsLoading, loxoPlacementsError, showToast]);

  // Run the removal sync after every placements/drafts refresh.
  useEffect(() => { syncLoxoRemovals(); }, [syncLoxoRemovals]);

  // Near-real-time: re-pull placements + drafts on a timer. Each refresh
  // re-triggers syncLoxoRemovals through the effect above.
  useEffect(() => {
    const POLL_MS = 90_000;
    const id = setInterval(() => {
      loadLoxoPlacements(null);
      loadLoxoDrafts();
    }, POLL_MS);
    return () => clearInterval(id);
  }, [loadLoxoPlacements, loadLoxoDrafts]);

  // New-placement detection + Adrian notification, independent of the Loxo
  // webhook. Runs on load and every 5 minutes while the portal is open; the
  // server route creates a pending draft for any new hired placement and
  // emails Adrian once. Vercel Cron runs the same scan when no one is online.
  useEffect(() => {
    let cancelled = false;
    const scan = async () => {
      try {
        const res = await fetch('/api/loxo/scan', { method: 'POST' });
        if (!res.ok) return;
        const data = await res.json().catch(() => null);
        if (!cancelled && data && (data.created > 0 || data.notified > 0)) {
          loadLoxoDrafts(); // surface the freshly-created pending drafts
        }
      } catch { /* best-effort */ }
    };
    scan();
    const id = setInterval(scan, 5 * 60 * 1000);
    return () => { cancelled = true; clearInterval(id); };
  }, [loadLoxoDrafts]);

  const appendLogEntry = useCallback(async (entry: LogEntry) => {
    setLogEntries((prev) => [...prev, entry]);
    try {
      const res = await fetch('/api/log', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(entry),
      });
      if (!res.ok) throw new Error(`log write failed (${res.status})`);
    } catch (err) {
      console.warn('[appendLogEntry] reverting:', err);
      setLogEntries((prev) => prev.filter((e) => e !== entry));
    }
  }, []);

  // ── Selection helpers ─────────────────────────────────────────────
  function clearActiveSource() {
    setActiveId(''); setActiveOneDriveId(null);
    setActiveLoxoId(null); setActiveLoxoPlacementId(null);
    setIsEditingPreview(false); userHasEdited.current = false;
  }

  const handleLocalSelect = useCallback((id: string) => {
    clearActiveSource();
    const inv = invoices.find((i) => i.id === id) || null;
    setActiveId(id); setActiveInvoice(inv);
  }, [invoices]);

  const handleOneDriveSelect = useCallback(async (file: OneDriveFile) => {
    clearActiveSource();
    setActiveOneDriveId(file.id); setFetchingFile(true); setActiveInvoice(null);
    try {
      const res = await fetch(`/api/onedrive/file?id=${encodeURIComponent(file.id)}`);
      if (!res.ok) throw new Error(`Failed (${res.status})`);
      const json = await res.json();
      if (!json.data) throw new Error('No file data returned');
      const binary = atob(json.data);
      const bytes  = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
      const wb     = XLSX.read(bytes, { type: 'array' });
      const result = extractFromWorkbook(wb, file.name);
      setActiveInvoice({ ...(result.invoice as PlacementInvoice), id: `od-${file.id}`, fileId: file.id });
      showToast(
        result.warnings.length > 0 ? `Extracted with ${result.warnings.length} warning(s)` : `Extracted (${Math.round(result.confidence * 100)}% confidence)`,
        result.warnings.length > 0 ? 'error' : 'success'
      );
    } catch (err) { showToast('Could not load this file', 'error'); }
    finally { setFetchingFile(false); }
  }, [showToast]);

  // Load a Loxo webhook draft (already has invoiceData saved)
  const handleLoxoDraftSelect = useCallback((draft: LoxoDraft) => {
    clearActiveSource();
    setActiveLoxoId(draft.id);
    const base = emptyInvoice();
    const inv: PlacementInvoice = {
      ...base,
      ...(draft.invoiceData as PlacementInvoice),
      id: draft.id,
      fileName: `Loxo placement #${draft.placementId}`,
      status: draft.status === 'pending' ? 'draft' : draft.status as any,
    };
    setActiveInvoice(inv);
    showToast(`Loaded: ${draft.candidateFullName || 'Loxo draft'}`, 'success');
  }, [showToast]);

  // Click a historical Loxo placement → fetch full detail on demand
  const handleLoxoPlacementSelect = useCallback(async (
    placement: LoxoPlacementSummary,
    opts: { force?: boolean } = {},
  ) => {
    const existingDraft = draftsByPlacementId.get(placement.id);

    // An APPROVED draft is the record of what was actually invoiced and sent,
    // so keep its saved snapshot. For everything else we re-fetch LIVE from
    // Loxo, so edits made in Loxo after the placement was created (a corrected
    // base salary, contract fee, etc.) are reflected. `force` always re-fetches.
    if (existingDraft && existingDraft.status === 'approved' && !existingDraft.deleted && !opts.force) {
      handleLoxoDraftSelect(existingDraft);
      return;
    }

    clearActiveSource();
    setActiveLoxoPlacementId(placement.id);
    setLoadingLoxoDetail(true);
    setActiveInvoice(null);

    try {
      // Uses the existing /api/loxo/generate endpoint — fetches all 4 records.
      // Pass summary fields as hints so the server can fall back to them if
      // the full API fetch (e.g. getJob) fails or returns empty data.
      const hintParams = new URLSearchParams({
        placementId:      String(placement.id),
        hint_institution: placement.institutionName ?? '',
        hint_candidate:   placement.candidateName   ?? '',
        hint_job_title:   placement.jobTitle        ?? '',
        hint_start_date:  placement.startDate       ?? '',
      });
      const res = await fetch(`/api/loxo/generate?${hintParams.toString()}`, { cache: 'no-store' });
      if (!res.ok) {
        const e = await res.json().catch(() => ({}));
        throw new Error(e.error || `Failed (${res.status})`);
      }
      const data = await res.json();
      if (!data.invoiceData) throw new Error('No invoice data returned');

      const base = emptyInvoice();
      const inv: PlacementInvoice = {
        ...base,
        ...(data.invoiceData as PlacementInvoice),
        id:       `loxo_${placement.id}`,
        fileName: `Loxo placement #${placement.id}`,
        status:   'draft',
      };
      setActiveInvoice(inv);

      // Refresh (or create) the stored draft snapshot with the LIVE data,
      // preserving the draft's identity and clearing any stale soft-delete.
      const now = new Date().toISOString();
      const draft: LoxoDraft = {
        id:                `loxo_${placement.id}`,
        placementId:       placement.id,
        status:            existingDraft && existingDraft.status !== 'approved' ? existingDraft.status : 'pending',
        createdAt:         existingDraft?.createdAt ?? now,
        candidateFullName: inv.candidateFullName,
        institutionName:   inv.institutionName,
        recruiter:         inv.recruiters?.[0]?.name ?? '',
        officialStartDate: inv.officialStartDate,
        invoiceAmount:     getInvoiceAmount(inv),
        invoiceData:       data.invoiceData,
      };

      if (existingDraft) {
        // Update the existing snapshot in place (PUT, so we don't duplicate it).
        fetch('/api/loxo/drafts', {
          method: 'PUT', headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ id: draft.id, updates: {
            candidateFullName: draft.candidateFullName,
            institutionName:   draft.institutionName,
            recruiter:         draft.recruiter,
            officialStartDate: draft.officialStartDate,
            invoiceAmount:     draft.invoiceAmount,
            invoiceData:       draft.invoiceData,
            deleted: false, deletedAt: null, deletedReason: null,
          } }),
        }).catch(console.warn);
      } else {
        fetch('/api/loxo/drafts', {
          method: 'POST', headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(draft),
        }).catch(console.warn);
      }
      setLoxoDrafts((prev) => {
        const deduped = prev.filter((d) => d.placementId !== placement.id);
        return [...deduped, draft];
      });

      showToast(
        `${existingDraft ? 'Refreshed' : 'Auto-filled'} from Loxo: ${inv.candidateFullName || 'placement #' + placement.id}`,
        'success'
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Failed to load placement';
      showToast(msg, 'error');
      setActiveLoxoPlacementId(null);
    } finally { setLoadingLoxoDetail(false); }
  }, [draftsByPlacementId, handleLoxoDraftSelect, showToast]);

  // Manual "pull the latest from Loxo" for the active placement — forces a
  // re-fetch even for approved invoices.
  const refreshActiveFromLoxo = useCallback(() => {
    const pid = activeLoxoPlacementId
      ?? (activeLoxoId?.startsWith('loxo_') ? Number(activeLoxoId.slice(5)) : null);
    if (pid == null || !Number.isFinite(pid)) return;
    const summary =
      loxoPlacements.find((pl) => pl.id === pid) ??
      historicalPlacements.find((pl) => pl.id === pid) ??
      {
        id: pid, candidateName: activeInvoice?.candidateFullName ?? '',
        institutionName: activeInvoice?.institutionName ?? '', jobTitle: '',
        startDate: activeInvoice?.officialStartDate ?? '', salary: 0, status: '', createdAt: '',
      };
    handleLoxoPlacementSelect(summary as LoxoPlacementSummary, { force: true });
  }, [activeLoxoPlacementId, activeLoxoId, loxoPlacements, historicalPlacements, activeInvoice, handleLoxoPlacementSelect]);

  // View a historical placement in the preview — fetches the full detail
  // from Loxo (placement + job + person + company) the same way an active
  // placement does, but does NOT create or save a draft, so the read-only
  // historical snapshot never pushes anything into the active queue.
  const handleLoxoHistoricalSelect = useCallback(async (placement: LoxoPlacementSummary) => {
    clearActiveSource();
    setActiveLoxoPlacementId(placement.id);
    setLoadingLoxoDetail(true);
    setActiveInvoice(null);
    try {
      const hintParams = new URLSearchParams({
        placementId:      String(placement.id),
        hint_institution: placement.institutionName ?? '',
        hint_candidate:   placement.candidateName   ?? '',
        hint_job_title:   placement.jobTitle        ?? '',
        hint_start_date:  placement.startDate       ?? '',
      });
      const res = await fetch(`/api/loxo/generate?${hintParams.toString()}`);
      if (!res.ok) {
        const e = await res.json().catch(() => ({}));
        throw new Error(e.error || `Failed (${res.status})`);
      }
      const data = await res.json();
      if (!data.invoiceData) throw new Error('No invoice data returned');

      const base = emptyInvoice();
      const existing = draftsByPlacementId.get(placement.id);
      const inv: PlacementInvoice = {
        ...base,
        ...(data.invoiceData as PlacementInvoice),
        id:       `loxo_${placement.id}`,
        fileName: `Loxo placement #${placement.id}`,
        status:   (existing?.status === 'approved' ? 'approved' : 'draft') as any,
      };
      setActiveInvoice(inv);
      showToast(`Loaded from Loxo: ${inv.candidateFullName || 'placement #' + placement.id}`, 'success');
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Failed to load placement';
      showToast(msg, 'error');
      setActiveLoxoPlacementId(null);
    } finally { setLoadingLoxoDetail(false); }
  }, [draftsByPlacementId, showToast]);


  const handleFileUpload = useCallback((file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = e.target?.result;
        if (!data) return;
        const wb     = XLSX.read(data, { type: 'binary' });
        const result = extractFromWorkbook(wb, file.name);
        const inv: PlacementInvoice = {
          ...(result.invoice as PlacementInvoice),
          id: generateId(), uploadedAt: new Date().toISOString(), status: 'draft',
        };
        clearActiveSource();
        setInvoices((prev) => [inv, ...prev]);
        setActiveId(inv.id); setActiveInvoice(inv);
        showToast(`Extracted (${Math.round(result.confidence * 100)}% confidence)`, 'success');
      } catch { showToast('Could not read file — please use .xlsx', 'error'); }
    };
    reader.readAsBinaryString(file);
  }, [showToast]);

  // ── Compensation edits (salary / fee% / payments) ─────────────────
  // Deep link from Adrian's "new placement" notification email:
  // /invoices?placement=<id> selects that placement and scrolls the Loxo
  // Placements section into view, once the placements list has loaded.
  useEffect(() => {
    if (deepLinkHandled.current) return;
    if (typeof window === 'undefined') return;
    const pidStr = new URLSearchParams(window.location.search).get('placement');
    if (!pidStr) { deepLinkHandled.current = true; return; }
    const pid = Number(pidStr);
    if (!Number.isFinite(pid)) { deepLinkHandled.current = true; return; }
    const target = loxoPlacements.find((pl) => pl.id === pid);
    if (!target) return; // wait for placements to load, then retry
    deepLinkHandled.current = true;
    handleLoxoPlacementSelect(target);
    setTimeout(() => {
      document.getElementById('loxo-placements')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }, 100);
  }, [loxoPlacements, handleLoxoPlacementSelect]);

  const handleCompChange = useCallback((updated: PlacementInvoice) => {
    userHasEdited.current = false; // regenerate the preview from data
    setActiveInvoice(updated);
    setInvoices((prev) => prev.map((i) => (i.id === updated.id ? updated : i)));
  }, []);

  // Manual "Client Invoice Information" edits. This data is supplemental, but
  // it IS rendered into the invoice email body, so we reset userHasEdited so
  // the email preview regenerates from data as the user types — building the
  // section out live in the center preview. We never auto-add recipients.
  const handleClientInvoiceInfoChange = useCallback((info: ClientInvoiceInfo) => {
    userHasEdited.current = false; // regenerate the preview from data
    setActiveInvoice((prev) => {
      if (!prev) return prev;
      const updated = { ...prev, clientInvoiceInfo: info };
      setInvoices((list) => list.map((i) => (i.id === updated.id ? updated : i)));
      return updated;
    });
  }, []);

  // ── Delete (soft) + restore ───────────────────────────────────────
  // Nothing is hard-deleted: items move to the collapsed "Deleted"
  // section in the sidebar and can be restored from there. Actual files
  // in OneDrive and placements in Loxo are never touched.

  const requestDeleteUpload = useCallback((inv: PlacementInvoice) => {
    setDeleteTarget({
      kind: 'upload', id: inv.id,
      label: inv.candidateFullName || inv.fileName || 'Unknown',
      subtitle: inv.institutionName || inv.fileName || '',
      status: (inv.status as string) || 'draft',
    });
  }, []);

  const requestDeleteOneDrive = useCallback((file: OneDriveFile) => {
    const prior = logByFileId.get(file.id);
    setDeleteTarget({
      kind: 'onedrive', id: file.id,
      label: file.name.replace(/\.xlsx?$/i, ''),
      subtitle: 'OneDrive',
      status: prior ? 'approved' : 'pending',
      fileName: file.name,
    });
  }, [logByFileId]);

  const requestDeleteLoxo = useCallback((draft: LoxoDraft) => {
    setDeleteTarget({
      kind: 'loxo', id: draft.id,
      label: draft.candidateFullName || `Placement #${draft.placementId}`,
      subtitle: draft.institutionName || '',
      status: draft.status,
    });
  }, []);

  const confirmDelete = useCallback(() => {
    if (!deleteTarget) return;
    const now = new Date().toISOString();
    const t = deleteTarget;
    setDeleteTarget(null);

    if (t.kind === 'upload') {
      setInvoices((prev) => prev.map((inv) =>
        inv.id === t.id ? ({ ...inv, deleted: true, deletedAt: now } as any) : inv
      ));
      if (t.id === activeId) { setActiveId(''); setActiveInvoice(null); }
    } else if (t.kind === 'onedrive') {
      setDeletedOneDrive((prev) => [
        { id: t.id, name: t.fileName || t.label, deletedAt: now },
        ...prev.filter((e) => e.id !== t.id),
      ]);
      if (t.id === activeOneDriveId) { setActiveOneDriveId(null); setActiveInvoice(null); }
    } else if (t.kind === 'loxo') {
      fetch('/api/loxo/drafts', {
        method: 'PUT', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ id: t.id, updates: { deleted: true, deletedAt: now, deletedReason: 'user' } }),
      }).catch(console.warn);
      setLoxoDrafts((prev) => prev.map((d) =>
        d.id === t.id ? { ...d, deleted: true, deletedAt: now, deletedReason: 'user' as const } : d
      ));
      if (t.id === activeLoxoId || `loxo_${activeLoxoPlacementId}` === t.id) {
        setActiveLoxoId(null); setActiveLoxoPlacementId(null); setActiveInvoice(null);
      }
    }
    showToast('Moved to Deleted', 'success');
  }, [deleteTarget, activeId, activeOneDriveId, activeLoxoId, activeLoxoPlacementId, showToast]);

  const handleRestore = useCallback((kind: 'upload' | 'onedrive' | 'loxo', id: string) => {
    if (kind === 'upload') {
      setInvoices((prev) => prev.map((inv) =>
        inv.id === id ? ({ ...inv, deleted: false, deletedAt: undefined } as any) : inv
      ));
    } else if (kind === 'onedrive') {
      setDeletedOneDrive((prev) => prev.filter((e) => e.id !== id));
    } else {
      fetch('/api/loxo/drafts', {
        method: 'PUT', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ id, updates: { deleted: false, deletedAt: null, deletedReason: null } }),
      }).catch(console.warn);
      setLoxoDrafts((prev) => prev.map((d) =>
        d.id === id ? { ...d, deleted: false, deletedAt: undefined, deletedReason: undefined } : d
      ));
    }
    showToast('Restored', 'success');
  }, [showToast]);

  // ── Submit ────────────────────────────────────────────────────────
  const handleSubmitForApproval = useCallback(() => {
    if (activeInvoice) setSubmitModalOpen(true);
  }, [activeInvoice]);

  const confirmSubmit = useCallback(async () => {
    if (!activeInvoice) return;
    setSubmitModalOpen(false); setSubmitting(true);
    // Snapshot the preview exactly as it looks right now, including edits the
    // user hasn't committed with "Done editing" yet.
    const finalHtml = flushPreviewEdits();
    const updated: PlacementInvoice = {
      ...activeInvoice, status: 'submitted',
      ...(commissions.length > 0 ? { commissions } as any : {}),
      ...(userHasEdited.current ? { overrideHtml: finalHtml } as any : {}),
    };
    setActiveInvoice(updated);
    setInvoices((prev) => prev.map((i) => (i.id === activeInvoice.id ? updated : i)));

    const currentLoxoId = activeLoxoId ?? (activeLoxoPlacementId ? `loxo_${activeLoxoPlacementId}` : null);
    if (currentLoxoId) {
      fetch('/api/loxo/drafts', {
        method: 'PUT', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ id: currentLoxoId, updates: {
          status: 'submitted',
          invoiceData: updated,
          invoiceAmount: getInvoiceAmount(updated),
        } }),
      }).catch(console.warn);
      setLoxoDrafts((prev) => prev.map((d) => d.id === currentLoxoId ? { ...d, status: 'submitted' as const } : d));
    }

    try {
      await fetch('/api/invoices/submit', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          invoiceId: activeInvoice.id, candidateName: activeInvoice.candidateFullName,
          institutionName: activeInvoice.institutionName, fileName: activeInvoice.fileName, submittedBy: userName,
        }),
      });
      const candidate = activeInvoice.candidateFullName || 'a new candidate';
      const institution = activeInvoice.institutionName || 'a client bank';
      const position    = activeInvoice.newPosition || '';
      const appUrl      = process.env.NEXT_PUBLIC_APP_URL || '';
      const reviewUrl   = appUrl ? `${appUrl.replace(/\/$/, '')}/invoices` : '';
      const notificationHtml = `<div style="font-family:Arial,sans-serif;font-size:14px;color:#1F1F1C;max-width:560px;"><p>Hi Adrian,</p><p><strong>${userName}</strong> has submitted a new placement invoice for your review.</p><table cellpadding="3"><tr><td style="color:#666;padding-right:14px;">Candidate:</td><td><strong>${candidate}</strong></td></tr><tr><td style="color:#666;">Position:</td><td>${position}</td></tr><tr><td style="color:#666;">Institution:</td><td>${institution}</td></tr></table>${reviewUrl ? `<p><a href="${reviewUrl}" style="display:inline-block;padding:9px 18px;background:#1F4F8A;color:#fff;text-decoration:none;border-radius:6px;font-weight:600;font-size:13px;">Open Review Portal →</a></p>` : ''}</div>`;
      const notifyRes = await fetch('/api/email/send', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          to: 'adrianr@eggersesearch.com', cc: [],
          subject: `New invoice awaiting review — ${candidate}`,
          html: notificationHtml, replyTo: 'samayb@eggersesearch.com',
        }),
      });
      if (!notifyRes.ok) throw new Error('Notification send failed');
      showToast('Invoice submitted. Adrian has been notified.', 'success');
    } catch { showToast('Submitted (notification may not have sent)', 'error'); }
    finally { setSubmitting(false); }
  }, [activeInvoice, commissions, flushPreviewEdits, activeLoxoId, activeLoxoPlacementId, userName, showToast]);

  // ── Approve + send ────────────────────────────────────────────────
  const handleApprove = useCallback(() => {
    if (!activeInvoice || !email) return;
    setExcludedRecipients([]); // start each send with the full recipient list
    setExtraCc('');
    setModalOpen(true);
  }, [activeInvoice, email]);

  const confirmSend = useCallback(async () => {
    if (!activeInvoice || !email) return;
    setModalOpen(false); setSending(true);
    let followUpFailed = false;
    try {
      // What's on screen wins. Commit any in-progress edit, then take the live
      // preview HTML in preference to the snapshot saved at submit time. The
      // snapshot used to win here, so every edit made after submitting (or
      // after re-opening for a resend) was silently discarded and the stale
      // pre-edit body went out in the email instead.
      const htmlContent   = flushPreviewEdits()
        || (activeInvoice as any).overrideHtml
        || email.htmlBody;
      const invoiceForSend: PlacementInvoice = {
        ...activeInvoice, status: 'approved',
        approvedAt: new Date().toISOString(), approvedBy: userUsername,
        // Persist what actually went out, so a later re-open or resend starts
        // from the sent body rather than the older snapshot.
        ...(userHasEdited.current ? { overrideHtml: htmlContent } as any : {}),
      };
      const replyTo       = activeInvoice.recruiters[0]?.email || email.toEmail;
      const calAmount     = getInvoiceAmount(invoiceForSend);

      // Single send: ONE calendar invite to the attendee with everyone else
      // CC'd. Start from every default + form-extracted recipient, add any
      // extra CC, drop the ones Adrian removed, and de-dupe (case-insensitive).
      const excluded = new Set(excludedRecipients.map((e) => e.trim().toLowerCase()));
      const cc = [email.toEmail, ...email.ccEmails, ...(extraCc.trim() ? [extraCc.trim()] : [])]
        .map((a) => a.trim())
        .filter(Boolean)
        .filter((a, i, arr) => arr.findIndex((x) => x.toLowerCase() === a.toLowerCase()) === i)
        .filter((a) => !excluded.has(a.toLowerCase()));
      if (cc.length === 0) {
        throw new Error('Add at least one recipient before sending.');
      }
      const calRes = await fetch('/api/email/calendar-invite', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          invoiceId:          invoiceForSend.id,
          candidateFullName:  invoiceForSend.candidateFullName,
          newPosition:        invoiceForSend.newPosition,
          institutionName:    invoiceForSend.institutionName,
          bankLocationMarket: invoiceForSend.bankLocationMarket,
          officialStartDate:  invoiceForSend.officialStartDate,
          approvedBy:         invoiceForSend.approvedBy || 'Adrian',
          invoiceAmount:      calAmount,
          htmlDetails:        htmlContent,
          subject:            email.subject,
          cc,
          replyTo,
        }),
      });
      if (!calRes.ok) {
        const d = await calRes.json().catch(() => ({} as any));
        throw new Error(d.error || 'Calendar invite send failed');
      }

      // Placement follow-ups (Adrian thank-you at +10d, placement follow-up
      // at +100d). Additive and strictly non-fatal: the invoice + start-date
      // invite have already gone out, so a failure here must never throw and
      // undo the success. Skipped automatically when there's no start date.
      if (scheduleFollowUps && invoiceForSend.officialStartDate) {
        try {
          // Build the client stakeholder list for the follow-up reminders.
          // Prefer the user-entered Client Invoice Information (which now
          // carries a per-person mailing address); fall back to the extracted
          // hiring officials. A shared bank mailing address is passed too, so
          // any stakeholder without their own address can still be mailed care
          // of the client's office (the recruiter uses this to address the
          // thank-you envelope straight from the reminder).
          const cii = invoiceForSend.clientInvoiceInfo;
          const bankMailingAddress =
            (cii?.bankHeadquarters?.address || '').trim() ||
            [invoiceForSend.headquarters?.mailingAddress, invoiceForSend.headquarters?.cityStateZip]
              .map((s) => (s || '').trim()).filter(Boolean).join(', ');

          const ciiStakeholders = (cii?.hiringContacts || [])
            .filter((c) => c.name || c.email || c.phone || c.address)
            .map((c) => ({
              name: c.name, position: c.position, email: c.email, phone: c.phone,
              address: (c.address || '').trim(),
            }));

          const followUpHiring = ciiStakeholders.length > 0
            ? ciiStakeholders
            : (invoiceForSend.hiringOfficials || []);

          const followUpAp = invoiceForSend.apContact
            ? { ...invoiceForSend.apContact, address: (cii?.apBillingContact?.address || '').trim() }
            : invoiceForSend.apContact;

          const fuRes = await fetch('/api/email/follow-ups', {
            method: 'POST', headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              invoiceId:          invoiceForSend.id,
              candidateFullName:  invoiceForSend.candidateFullName,
              newPosition:        invoiceForSend.newPosition,
              institutionName:    invoiceForSend.institutionName,
              bankLocationMarket: invoiceForSend.bankLocationMarket,
              officialStartDate:  invoiceForSend.officialStartDate,
              hiringOfficials:    followUpHiring,
              apContact:          followUpAp,
              bankMailingAddress,
              replyTo,
            }),
          });
          const fu = await fuRes.json().catch(() => ({} as any));
          if (!fuRes.ok || !fu.ok) {
            followUpFailed = true;
            console.warn('[follow-ups] not scheduled:', fu.error || fuRes.statusText);
          } else {
            console.log('[follow-ups] scheduled', fu.dates, fu.results);
          }
        } catch (e: any) {
          followUpFailed = true;
          console.warn('[follow-ups] error:', e?.message || e);
        }
      }

      // Tracker — ALWAYS find-or-update the candidate's row instead of blindly
      // appending. The first send finds no match and appends; every later send
      // (resend, correction, or a re-approval after re-placement) matches the
      // existing row by candidate + bank and overwrites the data columns, so we
      // never get duplicate rows and the amount always reflects the latest edit.
      fetch('/api/tracker/append', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ invoice: invoiceForSend, commissions, mode: 'upsert' }),
      }).then((r) => r.json()).then((d) => {
        if (d.ok) console.log('[tracker] written at', d.range);
        else if (d.skipped) console.log('[tracker] skipped:', d.reason);
        else console.warn('[tracker] failed:', d.error);
      }).catch((e) => console.warn('[tracker] error:', e));

      // Mark draft as approved AND persist the final edited invoice, so the
      // sidebar amount and any later re-open reflect the corrected figures
      // (not the pre-edit snapshot).
      const currentLoxoId = activeLoxoId ?? (activeLoxoPlacementId ? `loxo_${activeLoxoPlacementId}` : null);
      if (currentLoxoId) {
        const updatedDraft = { ...invoiceForSend, ...(commissions.length > 0 ? { commissions } : {}) };
        fetch('/api/loxo/drafts', {
          method: 'PUT', headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ id: currentLoxoId, updates: {
            status: 'approved',
            invoiceData: updatedDraft,
            invoiceAmount: calAmount,
          } }),
        }).catch(console.warn);
        setLoxoDrafts((prev) => prev.map((d) => d.id === currentLoxoId ? { ...d, status: 'approved' as const, invoiceAmount: calAmount } : d));
      }

      const sentTo = cc;
      const baseMsg = `${resendMode ? 'Resent' : 'Sent'} to ${sentTo.length} recipient(s)`;
      showToast(
        followUpFailed ? `${baseMsg}. 90-day follow-ups couldn't be scheduled.` : baseMsg,
        followUpFailed ? 'error' : 'success',
      );
      setExtraCc('');
      setActiveInvoice(invoiceForSend);
      if (!activeOneDriveId && !activeLoxoId && !activeLoxoPlacementId) {
        setInvoices((prev) => prev.map((i) => (i.id === activeInvoice.id ? invoiceForSend : i)));
      }
      appendLogEntry(buildLogEntry(invoiceForSend, sentTo, activeOneDriveId ? 'onedrive' : 'upload'));
    } catch (err: any) {
      showToast(err?.text || err?.message || 'Send failed', 'error');
    } finally { setSending(false); setResendMode(false); }
  }, [activeInvoice, email, flushPreviewEdits, extraCc, excludedRecipients, activeOneDriveId, activeLoxoId, activeLoxoPlacementId, userUsername, commissions, resendMode, scheduleFollowUps, showToast, appendLogEntry]);

  const invoiceStatus = (activeInvoice?.status as string) || 'draft';
  const isLoxoSource  = !!(activeLoxoId || activeLoxoPlacementId);

  return (
    <div className="h-screen flex flex-col overflow-hidden">
      <header className="flex items-center justify-between px-5 py-3 border-b border-[var(--border)] bg-white flex-shrink-0">
        <div className="flex items-center gap-3">
          {/* eslint-disable-next-line @next/next/no-img-element */}
          <img src="/logo.png" alt="EES" className="h-7 w-auto" />
          <div>
            <div className="text-[13px] font-semibold text-[var(--text)]">Invoice Portal</div>
            <div className="text-[10px] text-[var(--gray)]">
              {isApprover ? 'Approver View' : 'Submitter View'} · {userName}
            </div>
          </div>
        </div>
        <div className="flex items-center gap-3">
          {activeInvoice && <StatusBadge status={invoiceStatus} />}
          <button onClick={async () => { await fetch('/api/auth/logout', { method: 'POST' }); window.location.href = '/login'; }}
            className="text-[12px] text-[var(--gray-dk)] hover:text-[var(--text)] px-3 py-1 rounded border border-[var(--border)] bg-white">
            Sign out
          </button>
        </div>
      </header>

      <div className="flex-1 grid overflow-hidden" style={{ gridTemplateColumns: '240px 1fr 260px' }}>
        <SidebarPanel
          // OneDrive
          oneDriveFiles={oneDriveFiles} oneDriveLoading={oneDriveLoading}
          oneDriveError={oneDriveError} activeOneDriveId={activeOneDriveId}
          onOneDriveSelect={handleOneDriveSelect} onRefresh={loadOneDriveFiles}
          logByFileId={logByFileId}
          // Loxo drafts (webhook-pushed)
          loxoDrafts={loxoDrafts} loxoDraftsLoading={loxoDraftsLoading}
          activeLoxoId={activeLoxoId} onLoxoDraftSelect={handleLoxoDraftSelect}
          onLoxoDraftsRefresh={loadLoxoDrafts}
          // Loxo historical placements
          loxoPlacements={loxoPlacements} loxoPlacementsLoading={loxoPlacementsLoading}
          loxoPlacementsError={loxoPlacementsError}
          activeLoxoPlacementId={activeLoxoPlacementId} loadingLoxoDetail={loadingLoxoDetail}
          onLoxoPlacementSelect={handleLoxoPlacementSelect}
          draftsByPlacementId={draftsByPlacementId}
          loxoPage={loxoScrollId} loxoTotal={loxoTotal}
          loxoHiddenCount={loxoHiddenCount}
          onLoxoLoadMore={() => loadLoxoPlacements(loxoScrollId)}
          onLoxoPlacementsRefresh={() => loadLoxoPlacements(null)}
          // Historical Data (read-only 2026 snapshot)
          historicalPlacements={historicalPlacements}
          historicalLoading={historicalLoading}
          historicalError={historicalError}
          historicalLoaded={historicalLoaded}
          onHistoricalLoad={loadHistorical}
          onHistoricalSelect={handleLoxoHistoricalSelect}
          // Local uploads
          invoices={invoices} activeLocalId={activeId}
          onLocalSelect={handleLocalSelect}
          onUpload={handleFileUpload} fileInputRef={fileInputRef}
          isSubmitter={isSubmitter}
          // Deleted section
          deletedOneDrive={deletedOneDrive}
          onDeleteUpload={requestDeleteUpload}
          onDeleteOneDrive={requestDeleteOneDrive}
          onDeleteLoxo={requestDeleteLoxo}
          onRestore={handleRestore}
        />

        <main className="overflow-y-auto bg-white">
          {fetchingFile || loadingLoxoDetail ? (
            <div className="h-full flex items-center justify-center">
              <div className="text-center">
                <div className="text-[13px] text-[var(--text)] font-medium mb-1">
                  {loadingLoxoDetail ? 'Fetching from Loxo…' : 'Loading…'}
                </div>
                <div className="text-[11px] text-[var(--gray)]">
                  {loadingLoxoDetail ? 'Pulling placement, job, candidate & company data' : ''}
                </div>
              </div>
            </div>
          ) : !activeInvoice ? (
            <EmptyState
              onPickFile={() => fileInputRef.current?.click()}
              isSubmitter={isSubmitter}
              pendingLoxoCount={loxoDrafts.filter((d) => d.status === 'pending' && !d.deleted && isAgedEnough(d.createdAt)).length}
              loxoPlacementsCount={loxoPlacements.length}
            />
          ) : (
            <PreviewPanel
              invoice={activeInvoice} email={email}
              editableHtml={editableHtml} onEditableHtmlChange={setEditableHtml}
              isEditing={isEditingPreview}
              onToggleEdit={() => setIsEditingPreview((v) => !v)}
              onMarkEdited={() => { userHasEdited.current = true; }}
              canEdit={isSubmitter ? invoiceStatus === 'draft' : isApprover && (invoiceStatus !== 'approved' || resendMode)}
              isLoxoSource={isLoxoSource}
              editorRef={previewEditorRef}
            />
          )}
        </main>

        <aside className="border-l border-[var(--border)] bg-[var(--bg)] overflow-y-auto">
          {activeInvoice && email && (
            <>
              {(() => {
                const activePid = activeLoxoPlacementId
                  ?? (activeLoxoId?.startsWith('loxo_') ? Number(activeLoxoId.slice(5)) : null);
                const live  = activePid != null ? loxoPlacements.find((pl) => pl.id === activePid) : undefined;
                const draft = activePid != null ? loxoDrafts.find((d) => d.placementId === activePid) : undefined;
                const reason = live?.hiredStatus === 'not_hired' || draft?.deletedReason === 'not_hired'
                  ? 'not_hired'
                  : draft?.deletedReason === 'loxo_removed'
                    ? 'loxo_removed'
                    : null;
                if (!reason) return null;
                const why = reason === 'loxo_removed'
                  ? 'This placement was removed in Loxo.'
                  : 'This candidate is no longer in a hired stage in Loxo.';
                return (
                  <div className="m-3 mb-0 rounded-md border border-[var(--red)] bg-[#FEF2F2] px-3 py-2">
                    <div className="text-[12px] font-semibold text-[var(--red)]">Invoice may not be needed</div>
                    <div className="text-[11px] text-[var(--text)] mt-[2px] leading-relaxed">
                      {why} You likely don&apos;t need to approve and send this invoice — confirm in Loxo before continuing.
                    </div>
                  </div>
                );
              })()}
              {isLoxoSource && (
                <div className="px-4 pt-3 flex items-center justify-between">
                  <span className="text-[10px] uppercase tracking-[.08em] text-[var(--gray-dk)]">Loxo source</span>
                  <button type="button" onClick={refreshActiveFromLoxo} disabled={loadingLoxoDetail}
                    className="text-[11px] text-[var(--blue)] hover:underline disabled:opacity-50">
                    {loadingLoxoDetail ? 'Refreshing…' : '↻ Refresh from Loxo'}
                  </button>
                </div>
              )}
              <div className="p-4 border-b border-[var(--border)]">
                <CompensationEditor
                  invoice={activeInvoice}
                  onChange={handleCompChange}
                  readOnly={invoiceStatus === 'approved' && !resendMode}
                />
                <CommissionEditor
                  recruiters={activeInvoice.recruiters} commissions={commissions}
                  onChange={(c) => { userHasEdited.current = false; setCommissions(c); }}
                  readOnly={invoiceStatus === 'approved' && !resendMode}
                  invoiceAmount={getInvoiceAmount(activeInvoice)}
                />
              </div>
              <ClientInvoiceInfoSection
                value={activeInvoice.clientInvoiceInfo}
                onChange={handleClientInvoiceInfoChange}
                readOnly={invoiceStatus === 'approved' && !resendMode}
                institutionName={activeInvoice.institutionName}
                invoiceId={activeInvoice.id}
              />
              {isApprover ? (
                <ApprovePanel invoice={activeInvoice} email={email} sending={sending} onApprove={handleApprove}
                  resendMode={resendMode}
                  onStartResend={() => setResendMode(true)}
                  onCancelResend={() => setResendMode(false)} />
              ) : (
                <SubmitPanel invoice={activeInvoice} email={email} submitting={submitting} onSubmit={handleSubmitForApproval} />
              )}
            </>
          )}
        </aside>
      </div>

      {submitModalOpen && activeInvoice && (
        <Modal onClose={() => setSubmitModalOpen(false)}>
          <div className="p-5 max-w-md">
            <h3 className="text-[16px] font-semibold mb-2">Submit for approval?</h3>
            <p className="text-[13px] text-[var(--gray-dk)] mb-4 leading-relaxed">
              Submit <strong>{activeInvoice.candidateFullName || 'this invoice'}</strong>&apos;s placement invoice for Adrian&apos;s review.
            </p>
            <div className="flex gap-2 justify-end">
              <button onClick={() => setSubmitModalOpen(false)}
                className="px-4 py-[6px] text-[13px] rounded-md border border-[var(--border)] bg-white hover:bg-[var(--bg)]">Cancel</button>
              <button onClick={confirmSubmit}
                className="px-4 py-[6px] text-[13px] rounded-md bg-[var(--blue)] text-white hover:opacity-90">Submit for Approval</button>
            </div>
          </div>
        </Modal>
      )}

      {modalOpen && email && activeInvoice && (
        <Modal onClose={() => setModalOpen(false)}>
          <div className="p-5 max-w-md">
            <h3 className="text-[16px] font-semibold mb-2">Approve and send invoice?</h3>
            {(() => {
              const excluded = new Set(excludedRecipients.map((e) => e.trim().toLowerCase()));
              const all = [email.toEmail, ...email.ccEmails]
                .map((a) => a.trim()).filter(Boolean)
                .filter((a, i, arr) => arr.findIndex((x) => x.toLowerCase() === a.toLowerCase()) === i);
              const active = all.filter((a) => !excluded.has(a.toLowerCase()));
              const extra  = extraCc.trim();
              const total  = active.length + (extra && !excluded.has(extra.toLowerCase()) ? 1 : 0);
              const toggle = (eml: string) => setExcludedRecipients((prev) =>
                prev.some((x) => x.toLowerCase() === eml.toLowerCase())
                  ? prev.filter((x) => x.toLowerCase() !== eml.toLowerCase())
                  : [...prev, eml]);
              return (
                <>
                  <p className="text-[13px] text-[var(--gray-dk)] mb-3 leading-relaxed">
                    The invoice + calendar invite will be sent to <strong>{total}</strong> recipient{total === 1 ? '' : 's'}. Remove anyone who shouldn’t receive it.
                  </p>
                  <div className="mb-3">
                    <label className="block text-[11px] font-semibold text-[var(--gray)] mb-1 uppercase tracking-[.07em]">Recipients</label>
                    <div className="flex flex-col gap-1 max-h-[180px] overflow-y-auto">
                      {all.map((eml) => {
                        const isOut = excluded.has(eml.toLowerCase());
                        const isTo  = eml.toLowerCase() === email.toEmail.toLowerCase();
                        return (
                          <div key={eml}
                            className={`flex items-center justify-between gap-2 px-2.5 py-[5px] rounded-md border text-[12px] ${isOut ? 'border-[var(--border)] bg-[var(--bg)] opacity-55' : 'border-[var(--border)] bg-white'}`}>
                            <span className={`truncate ${isOut ? 'line-through text-[var(--gray)]' : 'text-[var(--text)]'}`}>
                              {eml}{isTo && <span className="text-[10px] text-[var(--gray)] ml-1">(primary)</span>}
                            </span>
                            <button type="button" onClick={() => toggle(eml)}
                              className={`flex-shrink-0 text-[11px] font-medium px-1.5 py-[1px] rounded ${isOut ? 'text-[var(--blue)] hover:underline' : 'text-[var(--red)] hover:underline'}`}>
                              {isOut ? 'Add back' : 'Remove'}
                            </button>
                          </div>
                        );
                      })}
                      {all.length === 0 && (
                        <p className="text-[11px] text-[var(--gray)]">No default recipients on this invoice.</p>
                      )}
                    </div>
                    {total === 0 && (
                      <p className="text-[11px] text-[var(--red)] mt-1">At least one recipient is required to send.</p>
                    )}
                  </div>
                  <div className="mb-4">
                    <label className="block text-[11px] font-semibold text-[var(--gray)] mb-1 uppercase tracking-[.07em]">Add another recipient (optional)</label>
                    <input type="email" placeholder="another@example.com" value={extraCc}
                      onChange={(e) => setExtraCc(e.target.value)}
                      className="w-full border border-[var(--border)] rounded-md px-3 py-[6px] text-[13px] outline-none focus:border-[var(--blue)]" />
                  </div>
                </>
              );
            })()}
            <div className="flex items-start gap-2 mb-4 px-3 py-2 rounded-md bg-[var(--blue-lt)] border border-[var(--border)]">
              <span className="text-[14px] mt-[1px]">📅</span>
              <div className="text-[11px] text-[var(--gray-dk)] leading-relaxed">A <strong>calendar invite</strong> will be sent to all recipients for the candidate&apos;s start date at 8:00 AM.</div>
            </div>
            <label className="flex items-start gap-2 mb-4 px-3 py-2 rounded-md border border-[var(--border)] bg-white cursor-pointer">
              <input type="checkbox" checked={scheduleFollowUps}
                onChange={(e) => setScheduleFollowUps(e.target.checked)}
                className="mt-[2px] accent-[var(--blue)]" />
              <span className="text-[11px] text-[var(--gray-dk)] leading-relaxed">
                Schedule <strong>placement follow-ups</strong>: a 10-day client thank-you reminder for Adrian, and a placement follow-up reminder for Adrian ~90 days after the thank-you.
                {!activeInvoice.officialStartDate && (
                  <span className="block text-[var(--red)] mt-0.5">No official start date on this invoice — follow-ups will be skipped.</span>
                )}
              </span>
            </label>
            <div className="flex gap-2 justify-end">
              <button onClick={() => setModalOpen(false)}
                className="px-4 py-[6px] text-[13px] rounded-md border border-[var(--border)] bg-white hover:bg-[var(--bg)]">Cancel</button>
              <button onClick={confirmSend}
                className="px-4 py-[6px] text-[13px] rounded-md bg-[var(--blue)] text-white hover:opacity-90">Approve &amp; Send</button>
            </div>
          </div>
        </Modal>
      )}

      {deleteTarget && (
        <Modal onClose={() => setDeleteTarget(null)}>
          <div className="p-5 max-w-md">
            <h3 className="text-[16px] font-semibold mb-2">Delete this invoice?</h3>
            <p className="text-[13px] text-[var(--gray-dk)] mb-3 leading-relaxed">
              <strong>{deleteTarget.label}</strong>{deleteTarget.subtitle ? <> · {deleteTarget.subtitle}</> : null}
            </p>
            {(deleteTarget.status === 'pending' || deleteTarget.status === 'submitted' || deleteTarget.status === 'draft') ? (
              <div className="flex items-start gap-2 mb-4 px-3 py-2 rounded-md bg-[#FFF3E0] border border-[#FFE082]">
                <span className="text-[14px] mt-[1px]">⚠️</span>
                <div className="text-[11px] text-[#E65100] leading-relaxed">
                  This invoice is still <strong>{deleteTarget.status}</strong> and has <strong>not been sent</strong>. Deleting it moves it to the Deleted section in the sidebar — you can restore it from there if this was an accident.
                </div>
              </div>
            ) : (
              <p className="text-[12px] text-[var(--gray-dk)] mb-4 leading-relaxed">
                It will be moved to the Deleted section in the sidebar, where it can be restored.
              </p>
            )}
            <div className="flex gap-2 justify-end">
              <button onClick={() => setDeleteTarget(null)}
                className="px-4 py-[6px] text-[13px] rounded-md border border-[var(--border)] bg-white hover:bg-[var(--bg)]">Cancel</button>
              <button onClick={confirmDelete}
                className="px-4 py-[6px] text-[13px] rounded-md bg-[var(--red)] text-white hover:opacity-90">Delete</button>
            </div>
          </div>
        </Modal>
      )}

      {toast && <Toast message={toast.message} type={toast.type} />}
    </div>
  );
}

// ── Client Invoice Information (manual entry) ─────────────────────────
// Compact, condensed-by-default section the user fills in by hand. Mirrors
// the "Client Invoice Information" form. Supplemental data only — it does
// not affect the invoice email or tracker.
//
// NOTE: the field/contact subcomponents are defined at MODULE level (not
// inside ClientInvoiceInfoSection) so their identity is stable across
// renders — otherwise each keystroke would remount the input and drop focus.
const CII_INPUT =
  'w-full border border-[var(--border)] rounded-md px-2 py-[5px] text-[12px] text-[var(--text)] outline-none focus:border-[var(--blue)] disabled:bg-[var(--bg)] disabled:text-[var(--gray-dk)]';
const CII_LABEL = 'block text-[9px] font-semibold uppercase tracking-[.06em] text-[var(--gray)] mb-[3px]';

function CIIField({ label, value, onChange, readOnly, type = 'text' }: {
  label: string; value: string; onChange: (v: string) => void; readOnly?: boolean; type?: string;
}) {
  return (
    <div>
      <label className={CII_LABEL}>{label}</label>
      <input type={type} value={value} disabled={readOnly}
        onChange={(e) => onChange(e.target.value)} className={CII_INPUT} />
    </div>
  );
}

function CIIYesNo({ value, onChange, readOnly }: {
  value: YesNo; onChange: (v: YesNo) => void; readOnly?: boolean;
}) {
  return (
    <div className="flex items-center gap-3">
      {(['yes', 'no'] as const).map((opt) => (
        <label key={opt} className={`flex items-center gap-1 text-[11px] ${readOnly ? 'opacity-70' : 'cursor-pointer'}`}>
          <input type="radio" disabled={readOnly} checked={value === opt}
            onChange={() => onChange(opt)} className="accent-[var(--blue)]" />
          <span className="capitalize">{opt}</span>
        </label>
      ))}
    </div>
  );
}

function CIIContactBlock({ title, contact, onChange, readOnly }: {
  title: string; contact: ClientInvoiceContact;
  onChange: (next: Partial<ClientInvoiceContact>) => void; readOnly?: boolean;
}) {
  return (
    <div className="rounded-md border border-[var(--border)] p-2 space-y-2">
      <div className="text-[10px] font-semibold text-[var(--text)]">{title}</div>
      <CIIField label="Name" value={contact.name} readOnly={readOnly} onChange={(v) => onChange({ name: v })} />
      <CIIField label="Position / Title" value={contact.position} readOnly={readOnly} onChange={(v) => onChange({ position: v })} />
      <CIIField label="Mailing Address (Street, City, State, ZIP)" value={contact.address || ''} readOnly={readOnly} onChange={(v) => onChange({ address: v })} />
      <CIIField label="Email" type="email" value={contact.email} readOnly={readOnly} onChange={(v) => onChange({ email: v })} />
      <CIIField label="Phone" type="tel" value={contact.phone} readOnly={readOnly} onChange={(v) => onChange({ phone: v })} />
      <div>
        <label className={CII_LABEL}>Invoice CC?</label>
        <CIIYesNo value={contact.invoiceCc} readOnly={readOnly} onChange={(v) => onChange({ invoiceCc: v })} />
      </div>
    </div>
  );
}

function BankDirectoryBanner({
  institutionName, onApply, readOnly,
}: {
  institutionName?: string;
  onApply: (record: BankRecord) => void;
  readOnly?: boolean;
}) {
  const [match, setMatch]     = useState<BankRecord | null>(null);
  const [loading, setLoading] = useState(false);
  const [showHistory, setShowHistory] = useState(false);

  useEffect(() => {
    const name = (institutionName || '').trim();
    if (!name) { setMatch(null); return; }
    let cancelled = false;
    setLoading(true);
    fetch(`/api/banks?name=${encodeURIComponent(name)}`)
      .then((res) => (res.ok ? res.json() : { record: null }))
      .then((data) => { if (!cancelled) setMatch(data.record ?? null); })
      .catch(() => { if (!cancelled) setMatch(null); })
      .finally(() => { if (!cancelled) setLoading(false); });
    return () => { cancelled = true; };
  }, [institutionName]);

  if (loading) {
    return <p className="text-[9px] text-[var(--gray)]">Checking for prior contact info on file…</p>;
  }
  if (!match) return null;

  const lastDate = match.current.recordedAt
    ? new Date(match.current.recordedAt).toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' })
    : '';

  return (
    <div className="rounded-md border border-[var(--blue)]/30 bg-[var(--blue)]/5 p-2 space-y-1.5">
      <div className="flex items-center justify-between gap-2">
        <p className="text-[10px] text-[var(--text)]">
          📇 We have contact info on file for <strong>{match.institutionName}</strong>
          {lastDate ? ` (last updated ${lastDate}${match.current.fromCandidate ? `, from ${match.current.fromCandidate}` : ''})` : ''}.
        </p>
        {!readOnly && (
          <button type="button" onClick={() => onApply(match)}
            className="shrink-0 text-[10px] font-medium text-[var(--blue)] hover:underline whitespace-nowrap">
            Autofill blank fields
          </button>
        )}
      </div>
      {match.history.length > 0 && (
        <button type="button" onClick={() => setShowHistory((v) => !v)}
          className="text-[9px] text-[var(--gray)] hover:underline">
          {showHistory ? 'Hide' : 'View'} {match.history.length} prior contact record{match.history.length === 1 ? '' : 's'}
        </button>
      )}
      {showHistory && (
        <div className="space-y-1.5 pt-1 border-t border-[var(--blue)]/20">
          {match.history.map((snap, i) => {
            const d = snap.recordedAt
              ? new Date(snap.recordedAt).toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' })
              : 'unknown date';
            const apName  = snap.apBillingContact.name  || '—';
            const apEmail = snap.apBillingContact.email || '—';
            const hire    = snap.hiringContacts.find((c) => c.name || c.email);
            return (
              <div key={i} className="text-[9px] text-[var(--gray-dk)] leading-relaxed">
                <span className="font-medium">{d}</span>
                {snap.fromCandidate ? ` (${snap.fromCandidate})` : ''}
                {' — '}AP: {apName} {apEmail !== '—' ? `<${apEmail}>` : ''}
                {hire ? ` · Hiring/HR: ${hire.name || hire.email}` : ''}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

function ClientInvoiceInfoSection({ value, onChange, readOnly, institutionName, invoiceId }: {
  value?: ClientInvoiceInfo;
  onChange: (info: ClientInvoiceInfo) => void;
  readOnly?: boolean;
  institutionName?: string;
  invoiceId?: string;
}) {
  const info = value ?? emptyClientInvoiceInfo();
  const [open, setOpen] = useState(false);
  const [expanded, setExpanded] = useState(false);

  function patch(next: Partial<ClientInvoiceInfo>) {
    onChange({ ...info, ...next });
  }
  function patchContact(idx: number, next: Partial<ClientInvoiceContact>) {
    onChange({
      ...info,
      hiringContacts: info.hiringContacts.map((c, i) => (i === idx ? { ...c, ...next } : c)),
    });
  }

  // Fill in HQ / AP / hiring-official fields from the bank directory's last
  // known record for this institution. Only fills fields that are currently
  // blank, so it never clobbers something the user already typed in.
  function applyBankMatch(record: BankRecord) {
    const cur = record.current;
    onChange({
      ...info,
      bankHeadquarters: {
        bankName: info.bankHeadquarters.bankName || cur.bankHeadquarters.bankName,
        address:  info.bankHeadquarters.address  || cur.bankHeadquarters.address,
      },
      apBillingContact: {
        name:    info.apBillingContact.name    || cur.apBillingContact.name,
        address: info.apBillingContact.address || cur.apBillingContact.address,
        phone:   info.apBillingContact.phone   || cur.apBillingContact.phone,
        email:   info.apBillingContact.email   || cur.apBillingContact.email,
      },
      hiringContacts: info.hiringContacts.map((c, i) => {
        const src = cur.hiringContacts[i];
        if (!src) return c;
        return {
          name:      c.name      || src.name,
          position:  c.position  || src.position,
          email:     c.email     || src.email,
          phone:     c.phone     || src.phone,
          invoiceCc: c.invoiceCc || src.invoiceCc,
          address:   c.address   || src.address || '',
        };
      }),
    });
    setExpanded(true);
  }

  return (
    <div className="border-b border-[var(--border)]">
      <button type="button" onClick={() => setOpen((v) => !v)}
        className="w-full px-4 py-3 flex items-center justify-between text-left hover:bg-[var(--bg)]">
        <div className="flex items-center gap-1">
          <span className={`text-[9px] text-[var(--gray)] transition-transform ${open ? 'rotate-90' : ''}`}>▶</span>
          <span className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray-dk)]">Client Invoice Information</span>
        </div>
        <span className="text-[9px] text-[var(--gray)]">{open ? 'Hide' : 'Add'}</span>
      </button>

      {open && (
        <div className="px-4 pb-4 space-y-3">
          {/* key={invoiceId}: forces a fresh mount (and fresh fetch) every time
              you switch to a different invoice, even when the institution
              name STRING is identical to the previous invoice (e.g. two
              different candidates both placed at "First Financial Bank").
              Without this, React sees the institutionName prop hasn't
              changed and skips re-running the lookup effect, silently
              showing a stale result from whichever invoice was open first. */}
          <BankDirectoryBanner key={invoiceId} institutionName={institutionName} onApply={applyBankMatch} readOnly={readOnly} />

          {/* 1st Placement with Client? */}
          <div>
            <label className={CII_LABEL}>1st Placement with Client?</label>
            <CIIYesNo value={info.firstPlacementWithClient} readOnly={readOnly}
              onChange={(v) => patch({ firstPlacementWithClient: v })} />
            <p className="text-[9px] text-[var(--gray)] mt-1 leading-relaxed">
              Yes: complete Bank HQ &amp; AP/Billing in additional info. No: complete Hiring Official / HR Contacts.
            </p>
          </div>

          {/* Condensed default: primary hiring / HR contact */}
          <CIIContactBlock title="Hiring Official / HR Contact 1"
            contact={info.hiringContacts[0]} readOnly={readOnly}
            onChange={(n) => patchContact(0, n)} />

          {/* Progressive disclosure for the rest */}
          {!expanded ? (
            <button type="button" onClick={() => setExpanded(true)}
              className="text-[11px] text-[var(--blue)] hover:underline">
              + Add additional invoice information
            </button>
          ) : (
            <div className="space-y-3">
              <div className="rounded-md border border-[var(--border)] p-2 space-y-2">
                <div className="text-[10px] font-semibold text-[var(--text)]">Bank Headquarters</div>
                <CIIField label="Bank Name" value={info.bankHeadquarters.bankName} readOnly={readOnly}
                  onChange={(v) => patch({ bankHeadquarters: { ...info.bankHeadquarters, bankName: v } })} />
                <CIIField label="Address (Street, City, State, ZIP)" value={info.bankHeadquarters.address} readOnly={readOnly}
                  onChange={(v) => patch({ bankHeadquarters: { ...info.bankHeadquarters, address: v } })} />
              </div>

              <div className="rounded-md border border-[var(--border)] p-2 space-y-2">
                <div className="text-[10px] font-semibold text-[var(--text)]">Accounts Payable / Billing Contact</div>
                <CIIField label="Name" value={info.apBillingContact.name} readOnly={readOnly}
                  onChange={(v) => patch({ apBillingContact: { ...info.apBillingContact, name: v } })} />
                <CIIField label="Address (Street, City, State, ZIP)" value={info.apBillingContact.address} readOnly={readOnly}
                  onChange={(v) => patch({ apBillingContact: { ...info.apBillingContact, address: v } })} />
                <CIIField label="Phone" type="tel" value={info.apBillingContact.phone} readOnly={readOnly}
                  onChange={(v) => patch({ apBillingContact: { ...info.apBillingContact, phone: v } })} />
                <CIIField label="Email" type="email" value={info.apBillingContact.email} readOnly={readOnly}
                  onChange={(v) => patch({ apBillingContact: { ...info.apBillingContact, email: v } })} />
              </div>

              <CIIContactBlock title="Hiring Official / HR Contact 2"
                contact={info.hiringContacts[1]} readOnly={readOnly}
                onChange={(n) => patchContact(1, n)} />
              <CIIContactBlock title="Hiring Official / HR Contact 3"
                contact={info.hiringContacts[2]} readOnly={readOnly}
                onChange={(n) => patchContact(2, n)} />

              <button type="button" onClick={() => setExpanded(false)}
                className="text-[11px] text-[var(--gray)] hover:underline">
                − Hide additional invoice information
              </button>
            </div>
          )}
        </div>
      )}
    </div>
  );
}

// ── Sidebar ───────────────────────────────────────────────────────────
interface SidebarPanelProps {
  oneDriveFiles: OneDriveFile[]; oneDriveLoading: boolean; oneDriveError: string | null;
  activeOneDriveId: string | null; onOneDriveSelect: (f: OneDriveFile) => void; onRefresh: () => void;
  logByFileId: Map<string, LogEntry>;
  loxoDrafts: LoxoDraft[]; loxoDraftsLoading: boolean;
  activeLoxoId: string | null; onLoxoDraftSelect: (d: LoxoDraft) => void; onLoxoDraftsRefresh: () => void;
  loxoPlacements: LoxoPlacementSummary[]; loxoPlacementsLoading: boolean; loxoPlacementsError: string | null;
  activeLoxoPlacementId: number | null; loadingLoxoDetail: boolean;
  onLoxoPlacementSelect: (p: LoxoPlacementSummary) => void;
  draftsByPlacementId: Map<number, LoxoDraft>;
  loxoPage: string | null; loxoTotal: number;
  loxoHiddenCount: number;
  onLoxoLoadMore: () => void; onLoxoPlacementsRefresh: () => void;
  // Historical Data (read-only 2026 snapshot)
  historicalPlacements: LoxoPlacementSummary[];
  historicalLoading: boolean;
  historicalError: string | null;
  historicalLoaded: boolean;
  onHistoricalLoad: () => void;
  onHistoricalSelect: (p: LoxoPlacementSummary) => void;
  invoices: PlacementInvoice[]; activeLocalId: string;
  onLocalSelect: (id: string) => void;
  onUpload: (file: File) => void; fileInputRef: React.RefObject<HTMLInputElement>;
  isSubmitter: boolean;
  // Deleted section
  deletedOneDrive: DeletedOneDriveEntry[];
  onDeleteUpload: (inv: PlacementInvoice) => void;
  onDeleteOneDrive: (f: OneDriveFile) => void;
  onDeleteLoxo: (d: LoxoDraft) => void;
  onRestore: (kind: 'upload' | 'onedrive' | 'loxo', id: string) => void;
}

function SidebarPanel(p: SidebarPanelProps) {
  const pendingDraftCount = p.loxoDrafts.filter((d) => d.status === 'pending' && !d.deleted && isAgedEnough(d.createdAt)).length;
  // The active "Loxo Placements" list tracks NEW placements from the last
  // 24 hours, and keeps any placement that has an in-progress (pending or
  // submitted) draft until its invoice is approved. Once approved it drops
  // out here and is shown under Historical Data instead.
  // The live Loxo fetch only looks back 30 days. A still-pending/submitted
  // placement that ages past that window would otherwise fall out of the
  // fetch and silently disappear (or drift into Historical Data) even though
  // it was never approved. Re-introduce those active drafts as synthetic rows
  // so an unapproved placement ALWAYS stays in Loxo Placements until approval,
  // regardless of age. (Deleted / not-hired drafts are excluded — the removal
  // sync already moves those to the Deleted section.)
  const liveIds = new Set(p.loxoPlacements.map((pl) => pl.id));
  const orphanActivePlacements: LoxoPlacementSummary[] = p.loxoDrafts
    .filter((d) =>
      !d.deleted &&
      (d.status === 'pending' || d.status === 'submitted') &&
      !liveIds.has(d.placementId))
    .map((d) => ({
      id:              d.placementId,
      candidateName:   d.candidateFullName,
      institutionName: d.institutionName,
      jobTitle:        d.invoiceData?.newPosition ?? '',
      startDate:       d.officialStartDate ?? '',
      salary:          0,
      status:          d.status,
      createdAt:       d.createdAt,
      hiredStatus:     'unknown',
    }));

  const unsentPlacements = [...p.loxoPlacements, ...orphanActivePlacements].filter((placement) => {
    const draft = p.draftsByPlacementId.get(placement.id);
    if (draft?.deleted) return false;
    // Candidate pulled out of the placement in Loxo — drop from the active
    // list (its draft, if any, is moved to Deleted by the removal sync).
    if (placement.hiredStatus === 'not_hired') return false;
    // Approved → it has been invoiced/sent → belongs in Historical Data.
    if (draft?.status === 'approved') return false;
    // Still in progress (pending/submitted) → keep it here until approved,
    // regardless of age. Otherwise only surface it while it's new (<24h).
    const hasActiveDraft = draft?.status === 'pending' || draft?.status === 'submitted';
    return hasActiveDraft || isWithinActiveWindow(placement.createdAt);
  });
  // IDs currently shown in the active list — used to keep these same
  // placements OUT of Historical Data until they're approved.
  const activePlacementIds = new Set(unsentPlacements.map((pl) => pl.id));
  // Historical Data = approved placements + genuinely old records. A new,
  // un-approved placement that's still in the active list above is hidden
  // here until it's approved, so it doesn't appear in two places at once.
  const visibleHistorical = p.historicalPlacements.filter((pl) => !activePlacementIds.has(pl.id));
  const hasMore = p.loxoPage !== null;

  // ── Deleted section data (collapsed by default) ─────────────────
  const [deletedOpen, setDeletedOpen] = useState(false);
  // ── Historical Data section (collapsed by default, lazy-loaded) ──
  const [historicalOpen, setHistoricalOpen] = useState(false);
  // ── Search queries (candidate / institution / role) ─────────────
  const [loxoQuery, setLoxoQuery] = useState('');
  const [histQuery, setHistQuery] = useState('');
  const filteredUnsent = loxoQuery.trim()
    ? unsentPlacements.filter((pl) => placementMatches(loxoQuery, pl))
    : unsentPlacements;
  const filteredHistorical = histQuery.trim()
    ? visibleHistorical.filter((pl) => placementMatches(histQuery, pl))
    : visibleHistorical;
  const deletedOneDriveIds = useMemo(
    () => new Set(p.deletedOneDrive.map((e) => e.id)),
    [p.deletedOneDrive]
  );
  const visibleOneDriveFiles = p.oneDriveFiles.filter((f) => !deletedOneDriveIds.has(f.id));
  const visibleInvoices      = p.invoices.filter((inv) => !(inv as any).deleted);

  interface DeletedItem {
    key: string; kind: 'upload' | 'onedrive' | 'loxo'; id: string;
    title: string; subtitle: string; status?: string; deletedAt: string; reason?: string;
  }
  const deletedItems: DeletedItem[] = useMemo(() => {
    const items: DeletedItem[] = [];
    for (const d of p.loxoDrafts) {
      if (!d.deleted) continue;
      items.push({
        key: `loxo-${d.id}`, kind: 'loxo', id: d.id,
        title: d.candidateFullName || `Placement #${d.placementId}`,
        subtitle: d.institutionName || 'Loxo',
        status: d.status, deletedAt: d.deletedAt || '',
        reason: d.deletedReason === 'loxo_removed' ? 'Removed in Loxo'
              : d.deletedReason === 'not_hired'    ? 'No longer hired in Loxo'
              : undefined,
      });
    }
    for (const inv of p.invoices) {
      if (!(inv as any).deleted) continue;
      items.push({
        key: `upload-${inv.id}`, kind: 'upload', id: inv.id,
        title: inv.candidateFullName || inv.fileName || 'Unknown',
        subtitle: inv.institutionName || inv.fileName || 'Manual upload',
        status: (inv.status as string) || 'draft', deletedAt: (inv as any).deletedAt || '',
      });
    }
    for (const e of p.deletedOneDrive) {
      items.push({
        key: `od-${e.id}`, kind: 'onedrive', id: e.id,
        title: e.name.replace(/\.xlsx?$/i, ''),
        subtitle: 'OneDrive', deletedAt: e.deletedAt,
      });
    }
    items.sort((a, b) => new Date(b.deletedAt || 0).getTime() - new Date(a.deletedAt || 0).getTime());
    return items;
  }, [p.loxoDrafts, p.invoices, p.deletedOneDrive]);

  return (
    <div className="border-r border-[var(--border)] bg-white overflow-y-auto flex flex-col h-full text-left">

      {/* ── Loxo Placements (new, last 24h — kept until approved) ─── */}
      <div id="loxo-placements" className="px-[14px] pt-3 pb-1 flex items-center justify-between flex-shrink-0 scroll-mt-2">
        <div className="flex items-center gap-1">
          <div className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray-dk)]">Loxo Placements</div>
          {pendingDraftCount > 0 && (
            <span className="flex items-center justify-center w-[16px] h-[16px] rounded-full bg-[var(--blue)] text-white text-[9px] font-bold">
              {pendingDraftCount}
            </span>
          )}
        </div>
        <button type="button" onClick={p.onLoxoPlacementsRefresh}
          className="text-[10px] text-[var(--blue)] hover:underline">Refresh</button>
      </div>
      {/* Status legend: distinguish pending vs sent at a glance */}
      <div className="px-[14px] pb-2 flex items-center gap-3 flex-shrink-0">
        <span className="flex items-center gap-1 text-[9px] text-[var(--gray-dk)]">
          <span className="w-[12px] h-[12px] rounded-full bg-[#FFF8E1] text-[#F57F17] text-[8px] font-bold flex items-center justify-center leading-none">✓</span>
          Pending
        </span>
        <span className="flex items-center gap-1 text-[9px] text-[var(--gray-dk)]">
          <span className="w-[12px] h-[12px] rounded-full bg-[var(--green-lt)] text-[var(--green)] text-[8px] font-bold flex items-center justify-center leading-none">✓</span>
          Sent
        </span>
      </div>

      {/* Search candidates / institutions in the active list */}
      {(unsentPlacements.length > 0 || loxoQuery) && (
        <div className="px-[14px] pb-2 flex-shrink-0">
          <div className="relative">
            <input
              type="text" value={loxoQuery}
              onChange={(e) => setLoxoQuery(e.target.value)}
              placeholder="Search placements…"
              className="w-full pl-7 pr-6 py-[6px] text-[11px] rounded-md border border-[var(--border)] bg-white focus:outline-none focus:border-[var(--blue)]" />
            <svg className="absolute left-2 top-1/2 -translate-y-1/2 text-[var(--gray)]" width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><circle cx="11" cy="11" r="8" /><line x1="21" y1="21" x2="16.65" y2="16.65" /></svg>
            {loxoQuery && (
              <button type="button" onClick={() => setLoxoQuery('')} title="Clear"
                className="absolute right-2 top-1/2 -translate-y-1/2 text-[var(--gray)] hover:text-[var(--text)] text-[12px] leading-none">✕</button>
            )}
          </div>
        </div>
      )}

      {p.loxoPlacementsLoading && p.loxoPlacements.length === 0 && (
        <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">Loading placements…</p>
      )}
      {p.loxoPlacementsError && (
        <p className="px-[14px] pb-2 text-[11px] text-[var(--red)] leading-relaxed">{p.loxoPlacementsError}</p>
      )}
      {!p.loxoPlacementsLoading && !p.loxoPlacementsError && unsentPlacements.length === 0 && (
        <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">
          {p.loxoHiddenCount > 0
            ? `No active placements — ${p.loxoHiddenCount} hidden (candidate not currently hired in Loxo).`
            : 'No placements found in Loxo.'}
        </p>
      )}
      {!p.loxoPlacementsLoading && unsentPlacements.length > 0 && filteredUnsent.length === 0 && loxoQuery && (
        <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">
          No active placements match “{loxoQuery.trim()}”. If it was already approved, check Historical Data below.
        </p>
      )}

      {filteredUnsent.map((placement) => {
        const isActive  = placement.id === p.activeLoxoPlacementId;
        const draft     = p.draftsByPlacementId.get(placement.id);
        const isLoading = p.loadingLoxoDetail && isActive;
        const status    = draft?.status ?? 'new';

        return (
          <div key={placement.id}
            className={`group flex items-start gap-[9px] pl-[14px] pr-[8px] py-[9px] border-l-[3px] text-left transition-all flex-shrink-0
              ${isActive ? 'bg-[var(--blue-lt)] border-[var(--blue)]' : 'border-transparent hover:bg-[var(--bg)]'}`}>
            <button type="button" onClick={() => p.onLoxoPlacementSelect(placement)}
              disabled={p.loadingLoxoDetail}
              className="flex items-start gap-[9px] flex-1 min-w-0 text-left disabled:opacity-60">
              {/* Status indicator: green check = sent (approved), yellow check = pending */}
              <div className={`flex-shrink-0 mt-[3px] w-[14px] h-[14px] rounded-full flex items-center justify-center text-[9px] font-bold leading-none
                ${isLoading            ? 'bg-[var(--border)] animate-pulse'
                : status === 'approved' ? 'bg-[var(--green-lt)] text-[var(--green)]'
                : status === 'submitted'? 'bg-[#FFF3E0] text-[#E65100]'
                : status === 'pending'  ? 'bg-[#FFF8E1] text-[#F57F17]'
                : 'bg-[var(--bg)] border border-[var(--border)]'}`}>
                {!isLoading && (status === 'approved' ? '✓' : status === 'submitted' ? '→' : status === 'pending' ? '✓' : '')}
              </div>
              <div className="flex-1 min-w-0">
                <div className="text-[11px] font-semibold text-[var(--text)] truncate">
                  {placement.candidateName || `Placement #${placement.id}`}
                </div>
                <div className="text-[10px] text-[var(--gray-dk)] truncate">
                  {placement.institutionName || placement.jobTitle || '—'}
                </div>
                <div className="flex items-center gap-2 mt-[2px]">
                  {placement.startDate && (
                    <span className="text-[9px] text-[var(--gray)]">
                      Start: {formatDate(placement.startDate)}
                    </span>
                  )}
                  {placement.salary > 0 && (
                    <span className="text-[9px] text-[var(--gray)]">
                      ${Math.round(placement.salary / 1000)}k
                    </span>
                  )}
                </div>
              </div>
            </button>
            {draft && <StatusBadge status={draft.status} />}
            {!draft && (
              <span className="text-[9px] text-[var(--gray)] flex-shrink-0 mt-[2px]">
                {isLoading ? 'loading…' : 'click to fill'}
              </span>
            )}
            {draft && !draft.deleted && (
              <button type="button" onClick={() => p.onDeleteLoxo(draft)} title="Delete"
                className="opacity-0 group-hover:opacity-100 text-[var(--gray)] hover:text-[var(--red)] px-1 flex-shrink-0">✕</button>
            )}
          </div>
        );
      })}

      {hasMore && (
        <button onClick={p.onLoxoLoadMore} disabled={p.loxoPlacementsLoading}
          className="mx-[14px] my-2 py-[6px] text-[11px] text-[var(--blue)] border border-[var(--border)] rounded-md hover:bg-[var(--bg)] disabled:opacity-50">
          {p.loxoPlacementsLoading ? 'Loading…' : `Load more (${p.loxoPlacements.length} of ${p.loxoTotal})`}
        </button>
      )}

      {/* ── OneDrive ─────────────────────────────────────────────── */}
      <div className="px-[14px] pt-3 pb-2 flex items-center justify-between border-t border-[var(--border)] mt-1 flex-shrink-0">
        <div className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray-dk)]">EES Placements (OneDrive)</div>
        <button type="button" onClick={p.onRefresh} className="text-[10px] text-[var(--blue)] hover:underline">Refresh</button>
      </div>
      {p.oneDriveLoading && <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">Loading…</p>}
      {p.oneDriveError  && <p className="px-[14px] pb-2 text-[11px] text-[var(--red)]">{p.oneDriveError}</p>}
      {!p.oneDriveLoading && visibleOneDriveFiles.length === 0 && !p.oneDriveError && (
        <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">No files in folder.</p>
      )}
      {visibleOneDriveFiles.map((file) => {
        const active = file.id === p.activeOneDriveId;
        const prior  = p.logByFileId.get(file.id);
        return (
          <div key={file.id}
            className={`group flex items-center gap-[9px] pl-[14px] pr-[8px] py-[9px] border-l-[3px] transition-all flex-shrink-0
              ${active ? 'bg-[var(--blue-lt)] border-[var(--blue)]' : 'border-transparent hover:bg-[var(--bg)]'}`}>
            <button type="button" onClick={() => p.onOneDriveSelect(file)} className="flex-1 min-w-0 text-left">
              <div className="text-[11px] font-semibold text-[var(--text)] truncate">{file.name.replace(/\.xlsx?$/i, '')}</div>
              <div className="text-[10px] text-[var(--gray-dk)] truncate">
                {prior ? `Sent ${new Date(prior.approvedAt).toLocaleDateString()}` : 'OneDrive'}
              </div>
            </button>
            {prior && (
              <span className="flex items-center justify-center flex-shrink-0 w-[18px] h-[18px] rounded-full" style={{ background: 'var(--green-lt)' }}>
                <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="var(--green)" strokeWidth="3.5" strokeLinecap="round" strokeLinejoin="round"><polyline points="20 6 9 17 4 12" /></svg>
              </span>
            )}
            <button type="button" onClick={() => p.onDeleteOneDrive(file)} title="Delete"
              className="opacity-0 group-hover:opacity-100 text-[var(--gray)] hover:text-[var(--red)] px-1 flex-shrink-0">✕</button>
          </div>
        );
      })}

      {/* ── Manual upload ─────────────────────────────────────────── */}
      <div className="px-[14px] pt-3 pb-2 flex items-center justify-between border-t border-[var(--border)] mt-1 flex-shrink-0">
        <div className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray-dk)]">
          {p.isSubmitter ? 'My Invoices' : 'Manual Uploads'}
        </div>
        <button type="button" onClick={() => p.fileInputRef.current?.click()}
          className="text-[10px] text-[var(--blue)] hover:underline">+ Upload</button>
        <input ref={p.fileInputRef} type="file" accept=".xlsx,.xls"
          onChange={(e) => { const f = e.target.files?.[0]; if (f) p.onUpload(f); e.target.value = ''; }}
          className="hidden" />
      </div>
      <div className="pb-2">
        {visibleInvoices.length === 0 ? (
          <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">No invoices yet.</p>
        ) : (
          visibleInvoices.map((inv) => {
            const active = inv.id === p.activeLocalId;
            return (
              <div key={inv.id}
                className={`group flex items-center gap-[6px] pl-[14px] pr-[8px] py-[9px] border-l-[3px] transition-all
                  ${active ? 'bg-[var(--blue-lt)] border-[var(--blue)]' : 'border-transparent hover:bg-[var(--bg)]'}`}>
                <button type="button" onClick={() => p.onLocalSelect(inv.id)} className="flex-1 min-w-0 text-left">
                  <div className="text-[11px] font-semibold text-[var(--text)] truncate">{inv.candidateFullName || inv.fileName || 'Unknown'}</div>
                  <div className="text-[10px] text-[var(--gray-dk)] truncate">{inv.institutionName || inv.fileName}</div>
                </button>
                <StatusBadge status={(inv.status as string) || 'draft'} />
                <button type="button" onClick={() => p.onDeleteUpload(inv)} title="Delete"
                  className="opacity-0 group-hover:opacity-100 text-[var(--gray)] hover:text-[var(--red)] px-1">✕</button>
              </div>
            );
          })
        )}
      </div>

      {/* ── Historical Data (read-only 2026 snapshot) ─────────────── */}
      <div className="border-t border-[var(--border)] mt-1 flex-shrink-0">
        <button type="button"
          onClick={() => {
            const next = !historicalOpen;
            setHistoricalOpen(next);
            if (next && !p.historicalLoaded && !p.historicalLoading) p.onHistoricalLoad();
          }}
          className="w-full px-[14px] pt-3 pb-2 flex items-center justify-between text-left hover:bg-[var(--bg)]">
          <div className="flex items-center gap-1">
            <span className={`text-[9px] text-[var(--gray)] transition-transform ${historicalOpen ? 'rotate-90' : ''}`}>▶</span>
            <span className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray-dk)]">Historical Data</span>
            <span className="text-[9px] text-[var(--gray)]">{HISTORICAL_YEAR}</span>
          </div>
          {p.historicalLoaded && (
            <span className="text-[10px] text-[var(--gray)]">
              {histQuery.trim() ? `${filteredHistorical.length}/${visibleHistorical.length}` : visibleHistorical.length}
            </span>
          )}
        </button>
        {historicalOpen && (
          <>
            {p.historicalLoaded && !p.historicalLoading && (visibleHistorical.length > 0 || histQuery) && (
              <div className="px-[14px] pb-2 flex-shrink-0">
                <div className="relative">
                  <input
                    type="text" value={histQuery}
                    onChange={(e) => setHistQuery(e.target.value)}
                    placeholder="Search historical…"
                    className="w-full pl-7 pr-6 py-[6px] text-[11px] rounded-md border border-[var(--border)] bg-white focus:outline-none focus:border-[var(--blue)]" />
                  <svg className="absolute left-2 top-1/2 -translate-y-1/2 text-[var(--gray)]" width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><circle cx="11" cy="11" r="8" /><line x1="21" y1="21" x2="16.65" y2="16.65" /></svg>
                  {histQuery && (
                    <button type="button" onClick={() => setHistQuery('')} title="Clear"
                      className="absolute right-2 top-1/2 -translate-y-1/2 text-[var(--gray)] hover:text-[var(--text)] text-[12px] leading-none">✕</button>
                  )}
                </div>
              </div>
            )}
            {p.historicalLoading && (
              <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">Loading {HISTORICAL_YEAR} placements…</p>
            )}
            {p.historicalError && (
              <p className="px-[14px] pb-2 text-[11px] text-[var(--red)] leading-relaxed">{p.historicalError}</p>
            )}
            {p.historicalLoaded && !p.historicalLoading && visibleHistorical.length === 0 && (
              <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">No placements recorded in {HISTORICAL_YEAR}.</p>
            )}
            {p.historicalLoaded && !p.historicalLoading && visibleHistorical.length > 0 && filteredHistorical.length === 0 && histQuery && (
              <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">No historical placements match “{histQuery.trim()}”.</p>
            )}
            {filteredHistorical.map((placement) => {
              const isActive  = placement.id === p.activeLoxoPlacementId;
              const isLoading = p.loadingLoxoDetail && isActive;
              const draft     = p.draftsByPlacementId.get(placement.id);
              // Historical rows show the SAME status indicator as the active
              // Loxo Placements list. An approved placement that moved here
              // keeps its green "sent" check; a pending/submitted one keeps its
              // yellow/orange marker. Items that reached Historical Data without
              // a tracked draft are completed/closed placements, so they read
              // as sent (green).
              const status    = draft?.status ?? 'approved';
              return (
                <button key={`hist-${placement.id}`} type="button"
                  onClick={() => p.onHistoricalSelect(placement)}
                  disabled={p.loadingLoxoDetail}
                  className={`group w-full flex items-start gap-[9px] pl-[14px] pr-[8px] py-[8px] border-l-[3px] text-left transition-all disabled:opacity-60
                    ${isActive ? 'bg-[var(--blue-lt)] border-[var(--blue)]' : 'border-transparent hover:bg-[var(--bg)]'}`}>
                  {/* Status indicator: green check = sent (approved), yellow check = pending */}
                  <div className={`flex-shrink-0 mt-[3px] w-[14px] h-[14px] rounded-full flex items-center justify-center text-[9px] font-bold leading-none
                    ${isLoading            ? 'bg-[var(--border)] animate-pulse'
                    : status === 'approved' ? 'bg-[var(--green-lt)] text-[var(--green)]'
                    : status === 'submitted'? 'bg-[#FFF3E0] text-[#E65100]'
                    : status === 'pending'  ? 'bg-[#FFF8E1] text-[#F57F17]'
                    : 'bg-[var(--bg)] border border-[var(--border)]'}`}>
                    {!isLoading && (status === 'approved' ? '✓' : status === 'submitted' ? '→' : status === 'pending' ? '✓' : '')}
                  </div>
                  <div className="flex-1 min-w-0">
                    <div className="text-[11px] font-semibold text-[var(--text)] truncate">
                      {placement.candidateName || `Placement #${placement.id}`}
                    </div>
                    <div className="text-[10px] text-[var(--gray-dk)] truncate">
                      {placement.institutionName || placement.jobTitle || '—'}
                    </div>
                    <div className="flex items-center gap-2 mt-[2px]">
                      {placement.startDate && (
                        <span className="text-[9px] text-[var(--gray)]">
                          Start: {formatDate(placement.startDate)}
                        </span>
                      )}
                      {placement.salary > 0 && (
                        <span className="text-[9px] text-[var(--gray)]">
                          ${Math.round(placement.salary / 1000)}k
                        </span>
                      )}
                    </div>
                  </div>
                  <span className="text-[9px] text-[var(--gray)] flex-shrink-0 mt-[2px]">
                    {isLoading ? 'loading…' : 'view'}
                  </span>
                </button>
              );
            })}
          </>
        )}
      </div>

      {/* ── Deleted (collapsed dropdown) ──────────────────────────── */}
      <div className="border-t border-[var(--border)] mt-auto pb-4 flex-shrink-0">
        <button type="button" onClick={() => setDeletedOpen((v) => !v)}
          className="w-full px-[14px] pt-3 pb-2 flex items-center justify-between text-left hover:bg-[var(--bg)]">
          <div className="flex items-center gap-1">
            <span className={`text-[9px] text-[var(--gray)] transition-transform ${deletedOpen ? 'rotate-90' : ''}`}>▶</span>
            <span className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray-dk)]">Deleted</span>
          </div>
          {deletedItems.length > 0 && (
            <span className="text-[10px] text-[var(--gray)]">{deletedItems.length}</span>
          )}
        </button>
        {deletedOpen && (
          deletedItems.length === 0 ? (
            <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">Nothing deleted.</p>
          ) : (
            deletedItems.map((item) => (
              <div key={item.key}
                className="group flex items-center gap-[6px] pl-[14px] pr-[8px] py-[9px] border-l-[3px] border-transparent hover:bg-[var(--bg)] transition-all">
                <div className="flex-1 min-w-0 opacity-70">
                  <div className="text-[11px] font-semibold text-[var(--text)] truncate">{item.title}</div>
                  <div className="text-[10px] text-[var(--gray-dk)] truncate">
                    {item.subtitle}
                    {item.reason ? <span className="text-[var(--red)]"> · {item.reason}</span> : null}
                    {item.deletedAt ? <span> · {new Date(item.deletedAt).toLocaleDateString()}</span> : null}
                  </div>
                </div>
                {item.status && <StatusBadge status={item.status} />}
                <button type="button" onClick={() => p.onRestore(item.kind, item.id)} title="Restore"
                  className="text-[10px] text-[var(--blue)] hover:underline px-1 flex-shrink-0">Restore</button>
              </div>
            ))
          )
        )}
      </div>
    </div>
  );
}

// ── Empty state ───────────────────────────────────────────────────────
function EmptyState({ onPickFile, isSubmitter, pendingLoxoCount, loxoPlacementsCount }: {
  onPickFile: () => void; isSubmitter: boolean; pendingLoxoCount: number; loxoPlacementsCount: number;
}) {
  return (
    <div className="h-full flex items-center justify-center text-center p-8">
      <div>
        {pendingLoxoCount > 0 && (
          <div className="mb-3 px-4 py-3 rounded-lg bg-[#FFF8E1] border border-[#FFE082] text-[13px] text-[#F57F17] font-medium">
            ✦ {pendingLoxoCount} new Loxo {pendingLoxoCount === 1 ? 'placement' : 'placements'} ready to fill
          </div>
        )}
        {loxoPlacementsCount > 0 && pendingLoxoCount === 0 && (
          <div className="mb-3 px-4 py-2 rounded-lg bg-[var(--blue-lt)] border border-[var(--border)] text-[12px] text-[var(--blue)]">
            {loxoPlacementsCount} Loxo placements loaded — click any to auto-fill the form
          </div>
        )}
        <div className="text-[14px] text-[var(--text)] font-semibold mb-2">
          {isSubmitter ? 'Select a placement to get started' : 'Select an invoice to review'}
        </div>
        <div className="text-[12px] text-[var(--gray-dk)] mb-4 max-w-sm mx-auto">
          {isSubmitter
            ? 'Click any Loxo placement in the sidebar to auto-fill the invoice form, or upload an Excel file manually.'
            : 'Pick a placement from the sidebar to auto-fill and review, or load from OneDrive.'}
        </div>
        {isSubmitter && (
          <button onClick={onPickFile} className="px-4 py-2 text-[12px] rounded-md border border-[var(--border)] bg-white text-[var(--text)] hover:bg-[var(--bg)]">
            Upload .xlsx manually
          </button>
        )}
      </div>
    </div>
  );
}

// ── Preview panel ─────────────────────────────────────────────────────
function PreviewPanel({ invoice, email, editableHtml, onEditableHtmlChange, isEditing, onToggleEdit, onMarkEdited, canEdit, isLoxoSource, editorRef }: {
  invoice: PlacementInvoice; email: ReturnType<typeof buildEmail> | null;
  editableHtml: string; onEditableHtmlChange: (v: string) => void;
  isEditing: boolean; onToggleEdit: () => void; onMarkEdited: () => void;
  canEdit: boolean; isLoxoSource: boolean;
  editorRef: RefObject<HTMLDivElement>;
}) {
  // Owned by the parent so submit/send can read pending edits off the node.
  const editableRef = editorRef;

  function handleToggleEdit() {
    if (!isEditing) { onToggleEdit(); }
    else {
      if (editableRef.current) { onMarkEdited(); onEditableHtmlChange(editableRef.current.innerHTML); }
      onToggleEdit();
    }
  }

  useEffect(() => {
    if (isEditing && editableRef.current) {
      editableRef.current.innerHTML = editableHtml || email?.htmlBody || '';
      editableRef.current.focus();
    }
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isEditing]);

  if (!email) return null;

  return (
    <div className="p-5">
      {isLoxoSource && (
        <div className="mb-3 px-3 py-2 rounded-md bg-[#FFF8E1] border border-[#FFE082] flex items-center gap-2">
          <span className="text-[13px]">✦</span>
          <div className="text-[11px] text-[#E65100] leading-relaxed">
            <strong>Auto-filled from Loxo</strong> — review all fields before submitting. Edit the preview if anything needs correcting.
          </div>
        </div>
      )}
      <div className="mb-3 flex items-start justify-between">
        <div className="flex-1 min-w-0">
          <div className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray)]">Email Preview</div>
          <div className="text-[14px] font-semibold text-[var(--text)] mt-1 truncate">{email.subject}</div>
          <div className="text-[11px] text-[var(--gray-dk)] mt-1">To: {email.toEmail}</div>
          {email.ccEmails.length > 0 && <div className="text-[11px] text-[var(--gray-dk)]">Cc: {email.ccEmails.join(', ')}</div>}
        </div>
        {canEdit && (
          <button onClick={handleToggleEdit}
            className="ml-3 flex-shrink-0 px-3 py-[5px] text-[11px] font-semibold rounded-md border border-[var(--border)] bg-white hover:bg-[var(--bg)] text-[var(--text)]">
            {isEditing ? '✓ Done editing' : '✏ Edit preview'}
          </button>
        )}
      </div>
      {isEditing ? (
        <div className="border border-[var(--blue)] rounded-md">
          <div className="px-3 py-2 bg-[var(--blue-lt)] text-[11px] text-[var(--blue)] font-semibold border-b border-[var(--blue)] rounded-t-md select-none">
            Click to edit · save with &quot;Done editing&quot;
          </div>
          <div ref={editableRef} contentEditable suppressContentEditableWarning
            className="w-full p-4 bg-white outline-none" style={{ minHeight: 400, cursor: 'text', lineHeight: 1.55 }} />
        </div>
      ) : (
        <div className="border border-[var(--border)] rounded-md p-4 bg-white"
          dangerouslySetInnerHTML={{ __html: editableHtml || email.htmlBody }} />
      )}
      <details className="mt-4">
        <summary className="text-[11px] text-[var(--gray-dk)] cursor-pointer">Plain-text fallback</summary>
        <pre className="text-[11px] mt-2 p-3 bg-[var(--bg)] rounded border border-[var(--border)] whitespace-pre-wrap font-mono">{email.plainTextBody}</pre>
      </details>
      <details className="mt-3">
        <summary className="text-[11px] text-[var(--gray-dk)] cursor-pointer">Extracted data (debug)</summary>
        <div className="text-[11px] mt-2 p-3 bg-[var(--bg)] rounded border border-[var(--border)] grid grid-cols-2 gap-x-4 gap-y-1">
          <span className="text-[var(--gray)]">Candidate</span><span>{invoice.candidateFullName || '—'}</span>
          <span className="text-[var(--gray)]">New position</span><span>{invoice.newPosition || '—'}</span>
          <span className="text-[var(--gray)]">Institution</span><span>{invoice.institutionName || '—'}</span>
          <span className="text-[var(--gray)]">Market</span><span>{invoice.bankLocationMarket || '—'}</span>
          <span className="text-[var(--gray)]">Start date</span><span>{formatDate(invoice.officialStartDate) || '—'}</span>
          <span className="text-[var(--gray)]">Contract type</span><span>{invoice.contractType || '—'}</span>
          <span className="text-[var(--gray)]">Source</span><span>{isLoxoSource ? '✦ Loxo auto-fill' : 'Manual upload'}</span>
        </div>
      </details>
    </div>
  );
}

// ── Submit panel ──────────────────────────────────────────────────────
function SubmitPanel({ invoice, email, submitting, onSubmit }: {
  invoice: PlacementInvoice; email: ReturnType<typeof buildEmail>; submitting: boolean; onSubmit: () => void;
}) {
  const status    = (invoice.status as string) || 'draft';
  const canSubmit = status === 'draft';
  const invoiceAmount = getInvoiceAmount(invoice);
  return (
    <div className="p-4">
      <div className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray)] mb-3">Workflow</div>
      <div className="flex items-center gap-1 mb-4 text-[10px]">
        {['Draft', 'Submitted', 'Under Review', 'Approved'].map((s, i) => (
          <div key={s} className="flex items-center gap-1">
            <span className={`px-[5px] py-[2px] rounded-full font-semibold
              ${i === 0 && status === 'draft'        ? 'bg-[var(--bg)] text-[var(--gray-dk)] border border-[var(--border)]'
              : i === 1 && status === 'submitted'    ? 'bg-[#FFF3E0] text-[#E65100]'
              : i === 2 && status === 'under_review' ? 'bg-[#E3F2FD] text-[#1565C0]'
              : i === 3 && status === 'approved'     ? 'bg-[var(--green-lt)] text-[var(--green)]'
              : 'text-[var(--gray)] opacity-40'}`}>{s}</span>
            {i < 3 && <span className="text-[var(--gray)] opacity-40">›</span>}
          </div>
        ))}
      </div>
      <div className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray)] mb-2">Invoice Total</div>
      <div className="text-[20px] font-bold text-[var(--text)] mb-4">{formatCurrency(invoiceAmount)}</div>
      <div className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray)] mb-2">Submitting To</div>
      <div className="bg-white border border-[var(--border)] rounded-md p-2 text-[12px] mb-4">
        <div className="font-medium">adrianr@eggersesearch.com</div>
        <div className="text-[10px] text-[var(--gray-dk)]">Adrian Ridder (Approver)</div>
      </div>
      <button onClick={onSubmit} disabled={submitting || !canSubmit}
        className="w-full py-2 text-[13px] font-semibold rounded-md text-white hover:opacity-90 disabled:opacity-50 disabled:cursor-not-allowed"
        style={{ background: canSubmit ? 'var(--blue)' : 'var(--gray)' }}>
        {status === 'submitted' ? '✓ Submitted — awaiting Adrian'
          : status === 'approved' ? '✓ Approved'
          : submitting ? 'Submitting…' : 'Submit for Approval'}
      </button>
      {status === 'submitted' && (
        <p className="text-[11px] text-[var(--gray)] mt-2 text-center">Adrian has been notified.</p>
      )}
    </div>
  );
}

// ── Approve panel ─────────────────────────────────────────────────────
function ApprovePanel({ invoice, email, sending, onApprove, resendMode, onStartResend, onCancelResend }: {
  invoice: PlacementInvoice; email: ReturnType<typeof buildEmail>; sending: boolean; onApprove: () => void;
  resendMode: boolean; onStartResend: () => void; onCancelResend: () => void;
}) {
  const recipients = buildRecipientList(invoice);
  const { to, cc } = splitToCc(recipients);
  const status     = (invoice.status as string) || 'draft';
  const invoiceAmount = getInvoiceAmount(invoice);
  return (
    <div className="p-4">
      <div className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray)] mb-2">Recipients</div>
      <div className="mb-3">
        <div className="text-[9px] font-semibold uppercase tracking-wide text-[var(--gray)] mb-1">TO</div>
        <div className="bg-white border border-[var(--border)] rounded-md p-2 text-[12px]">
          <div className="font-medium">{to}</div>
          <div className="text-[10px] text-[var(--gray-dk)]">Aaron Rider (Managing Partner)</div>
        </div>
      </div>
      {cc.length > 0 && (
        <div className="mb-4">
          <div className="text-[9px] font-semibold uppercase tracking-wide text-[var(--gray)] mb-1">CC ({cc.length})</div>
          <div className="space-y-1">
            {recipients.filter((r) => r.role !== 'to_ap').map((r, idx) => {
              const label = r.role === 'cc_default' ? 'Default CC' : r.role === 'cc_recruiter' ? 'Recruiter' : 'Extra CC';
              return (
                <div key={`${r.email}-${idx}`} className="bg-white border border-[var(--border)] rounded-md px-2 py-[5px] text-[11px]">
                  <div className="flex items-center justify-between gap-1">
                    <div className="font-medium truncate">{r.email}</div>
                    <span className="text-[9px] font-semibold px-[5px] py-[1px] rounded-full bg-[var(--bg)] text-[var(--gray)] flex-shrink-0">{label}</span>
                  </div>
                  {r.name && <div className="text-[10px] text-[var(--gray-dk)]">{r.name}</div>}
                </div>
              );
            })}
          </div>
        </div>
      )}
      <div className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray)] mb-2 mt-4">Invoice Total</div>
      <div className="text-[20px] font-bold text-[var(--text)] mb-4">{formatCurrency(invoiceAmount)}</div>

      {status === 'approved' && !resendMode ? (
        <>
          <div className="w-full py-2 text-[13px] font-semibold rounded-md bg-[var(--green-lt)] text-[var(--green)] text-center">
            ✓ Approved &amp; Sent
          </div>
          <button onClick={onStartResend}
            className="w-full mt-2 py-2 text-[13px] font-semibold rounded-md border border-[var(--blue)] text-[var(--blue)] hover:bg-[var(--blue-lt)]">
            Resend invoice
          </button>
          <div className="text-[10px] text-[var(--gray)] mt-2 leading-relaxed text-center">
            Resend with corrected info if the wrong details went out. Updates the existing tracker row.
          </div>
        </>
      ) : resendMode ? (
        <>
          <button onClick={onApprove} disabled={sending}
            className="w-full py-2 text-[13px] font-semibold rounded-md bg-[var(--blue)] text-white hover:opacity-90 disabled:opacity-50 disabled:cursor-not-allowed">
            {sending ? 'Resending…' : 'Resend invoice now'}
          </button>
          <button onClick={onCancelResend} disabled={sending}
            className="w-full mt-2 py-2 text-[12px] rounded-md border border-[var(--border)] bg-white hover:bg-[var(--bg)] disabled:opacity-50">
            Cancel
          </button>
          <div className="text-[10px] text-[var(--gray)] mt-2 leading-relaxed text-center">
            Editing is unlocked — fix the details (or use Refresh from Loxo), then resend.
          </div>
        </>
      ) : (
        <button onClick={onApprove} disabled={sending}
          className="w-full py-2 text-[13px] font-semibold rounded-md bg-[var(--blue)] text-white hover:opacity-90 disabled:opacity-50 disabled:cursor-not-allowed">
          {sending ? 'Sending…' : 'Approve & Send Invoice'}
        </button>
      )}
      {email.subject && (
        <div className="text-[10px] text-[var(--gray)] mt-2 text-center truncate" title={email.subject}>
          Subject: {email.subject}
        </div>
      )}
    </div>
  );
}