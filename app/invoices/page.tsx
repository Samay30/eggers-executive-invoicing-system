'use client';

// app/invoices/page.tsx
// Submitters (Aaron/Jason): upload or pick Loxo placement → review → submit
// Approver (Adrian): review → approve and send

import { useState, useEffect, useRef, useCallback, useMemo } from 'react';
import * as XLSX from 'xlsx';
import { PlacementInvoice, RecruiterCommission, emptyInvoice } from '@/lib/types';
import { OneDriveFile } from '@/lib/graph';
import { extractFromWorkbook } from '@/lib/extractor';
import {
  buildEmail,
  buildRecipientList,
  splitToCc,
  formatCurrency,
  formatDate,
} from '@/lib/emailBuilder';
import { generateId } from '@/lib/utils';
import { loadInvoices, saveInvoices } from '@/lib/storage';
import { LogEntry, buildLogEntry, indexByFileId } from '@/lib/log';
import { useAuth, AuthLoadingScreen } from '@/hooks/useAuth';
import Toast from '@/components/ui/Toast';
import Modal from '@/components/ui/Modal';
import emailjs from '@emailjs/browser';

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
}

// ── Calendar invite generator ─────────────────────────────────────────
function generateAndDownloadICS(invoice: PlacementInvoice, invoiceAmount: number): void {
  function toICSDate(iso: string): string {
    if (iso && /^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso.replace(/-/g, '');
    return new Date().toISOString().split('T')[0].replace(/-/g, '');
  }
  function toICSTimestamp(date: Date): string {
    return date.toISOString().replace(/[-:]/g, '').split('.')[0] + 'Z';
  }
  const startDate  = toICSDate(invoice.officialStartDate);
  const endDateObj = new Date(
    parseInt(startDate.slice(0, 4)),
    parseInt(startDate.slice(4, 6)) - 1,
    parseInt(startDate.slice(6, 8)) + 1
  );
  const endDate   = `${endDateObj.getFullYear()}${String(endDateObj.getMonth() + 1).padStart(2, '0')}${String(endDateObj.getDate()).padStart(2, '0')}`;
  const now       = toICSTimestamp(new Date());
  const uid       = `ees-placement-${invoice.id}-${Date.now()}@eggersesearch.com`;
  const candidate = invoice.candidateFullName || 'Candidate';
  const bank      = invoice.institutionName   || 'Bank';
  const amountStr = invoiceAmount > 0 ? `$${Math.round(invoiceAmount).toLocaleString()}` : '';
  const summary   = `EES Placement: ${candidate} @ ${bank}`;
  const descLines = [
    `Candidate: ${candidate}`,
    `New Position: ${invoice.newPosition || ''}`,
    `Institution: ${bank}`,
    invoice.bankLocationMarket ? `Location: ${invoice.bankLocationMarket}` : '',
    amountStr ? `Invoice Amount: ${amountStr}` : '',
    `Approved by: ${invoice.approvedBy || 'Adrian'}`,
  ].filter(Boolean);
  const description = descLines.join('\\n').replace(/,/g, '\\,');
  const summaryEsc  = summary.replace(/,/g, '\\,').replace(/;/g, '\\;');
  const icsLines = [
    'BEGIN:VCALENDAR', 'VERSION:2.0',
    'PRODID:-//Eggers Executive Search//Invoice Portal//EN',
    'CALSCALE:GREGORIAN', 'METHOD:REQUEST', 'BEGIN:VEVENT',
    `UID:${uid}`, `DTSTAMP:${now}`,
    `DTSTART;VALUE=DATE:${startDate}`, `DTEND;VALUE=DATE:${endDate}`,
    `SUMMARY:${summaryEsc}`, `DESCRIPTION:${description}`,
    'STATUS:CONFIRMED', 'TRANSP:TRANSPARENT',
    'BEGIN:VALARM', 'TRIGGER:-P1D', 'ACTION:DISPLAY',
    `DESCRIPTION:Tomorrow: ${summaryEsc}`,
    'END:VALARM', 'END:VEVENT', 'END:VCALENDAR',
  ];
  const blob = new Blob([icsLines.join('\r\n')], { type: 'text/calendar;charset=utf-8' });
  const url  = URL.createObjectURL(blob);
  const a    = document.createElement('a');
  a.href = url;
  a.download = `EES_${candidate.replace(/\s+/g, '_')}_${startDate}.ics`;
  document.body.appendChild(a); a.click(); document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

const COMMISSION_OPTIONS = [10, 20, 25, 30, 33, 35, 40, 45, 50, 55, 60, 65, 70, 75, 80, 85, 90, 100];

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
function CommissionEditor({ recruiters, commissions, onChange, readOnly }: {
  recruiters: { name: string }[];
  commissions: RecruiterCommission[];
  onChange: (c: RecruiterCommission[]) => void;
  readOnly?: boolean;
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
          {commissions.reduce((s, c) => s + c.commissionPercent, 0) !== 100 && (
            <span className="text-[var(--amber)] ml-1">(should sum to 100%)</span>
          )}
        </div>
      )}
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
  const [loadingLoxoDetail, setLoadingLoxoDetail]   = useState(false);
  // Track which placement IDs already have a saved draft (to show status)
  const draftsByPlacementId = useMemo(() => {
    const map = new Map<number, LoxoDraft>();
    loxoDrafts.forEach((d) => map.set(d.placementId, d));
    return map;
  }, [loxoDrafts]);

  const [logEntries, setLogEntries] = useState<LogEntry[]>([]);
  const logByFileId = useMemo(() => indexByFileId(logEntries), [logEntries]);

  const [sending, setSending]       = useState(false);
  const [submitting, setSubmitting] = useState(false);
  const [modalOpen, setModalOpen]   = useState(false);
  const [submitModalOpen, setSubmitModalOpen] = useState(false);
  const [extraCc, setExtraCc]       = useState('');
  const [toast, setToast]           = useState<{ message: string; type?: 'success' | 'error' } | null>(null);

  const showToast = useCallback((message: string, type?: 'success' | 'error') => {
    setToast({ message, type });
    setTimeout(() => setToast(null), 3500);
  }, []);

  const fileInputRef = useRef<HTMLInputElement>(null);

  // ── Persist local invoices ────────────────────────────────────────
  const [hydrated, setHydrated] = useState(false);
  useEffect(() => {
    const persisted = loadInvoices();
    if (persisted.length > 0) {
      setInvoices(persisted);
      setActiveId(persisted[0].id);
      setActiveInvoice(persisted[0]);
    }
    setHydrated(true);
  }, []);
  useEffect(() => { if (hydrated) saveInvoices(invoices); }, [invoices, hydrated]);

  // ── Sync commissions when active invoice changes ──────────────────
  useEffect(() => {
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
      const qs  = scrollId ? `?scroll_id=${encodeURIComponent(scrollId)}&days=30` : '?days=30';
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
        setLoxoScrollId(data.scrollId ?? null);
      }
    } catch (err) {
      setLoxoPlacementsError(err instanceof Error ? err.message : 'Could not load Loxo placements');
    } finally { setLoxoPlacementsLoading(false); }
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
  const handleLoxoPlacementSelect = useCallback(async (placement: LoxoPlacementSummary) => {
    // If we already have a draft for this placement, just load that
    const existingDraft = draftsByPlacementId.get(placement.id);
    if (existingDraft) {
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
      const res = await fetch(`/api/loxo/generate?${hintParams.toString()}`);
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

      // Auto-save as a draft so it shows in the drafts section next time
      const draft: LoxoDraft = {
        id:                `loxo_${placement.id}`,
        placementId:       placement.id,
        status:            'pending',
        createdAt:         new Date().toISOString(),
        candidateFullName: inv.candidateFullName,
        institutionName:   inv.institutionName,
        recruiter:         inv.recruiters?.[0]?.name ?? '',
        officialStartDate: inv.officialStartDate,
        invoiceAmount:
          inv.contractType === 'contingent' ? inv.contingent.invoiceAmount
          : inv.contractType === 'retained'  ? inv.retained.invoiceAmount
          : 0,
        invoiceData: data.invoiceData,
      };
      // Save to OneDrive drafts store
      fetch('/api/loxo/drafts', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(draft),
      }).catch(console.warn);
      setLoxoDrafts((prev) => {
        const deduped = prev.filter((d) => d.placementId !== placement.id);
        return [...deduped, draft];
      });

      showToast(`Auto-filled from Loxo: ${inv.candidateFullName || 'placement #' + placement.id}`, 'success');
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Failed to load placement';
      showToast(msg, 'error');
      setActiveLoxoPlacementId(null);
    } finally { setLoadingLoxoDetail(false); }
  }, [draftsByPlacementId, handleLoxoDraftSelect, showToast]);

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

  const handleDelete = useCallback((id: string) => {
    if (!window.confirm('Delete this file?')) return;
    setInvoices((prev) => {
      const next = prev.filter((inv) => inv.id !== id);
      if (id === activeId) {
        if (next.length > 0) { setActiveId(next[0].id); setActiveInvoice(next[0]); }
        else { setActiveId(''); setActiveInvoice(null); }
      }
      return next;
    });
    showToast('File deleted', 'success');
  }, [activeId, showToast]);

  // ── Submit ────────────────────────────────────────────────────────
  const handleSubmitForApproval = useCallback(() => {
    if (activeInvoice) setSubmitModalOpen(true);
  }, [activeInvoice]);

  const confirmSubmit = useCallback(async () => {
    if (!activeInvoice) return;
    setSubmitModalOpen(false); setSubmitting(true);
    const updated: PlacementInvoice = {
      ...activeInvoice, status: 'submitted',
      ...(commissions.length > 0 ? { commissions } as any : {}),
      ...(userHasEdited.current ? { overrideHtml: editableHtml } as any : {}),
    };
    setActiveInvoice(updated);
    setInvoices((prev) => prev.map((i) => (i.id === activeInvoice.id ? updated : i)));

    const currentLoxoId = activeLoxoId ?? (activeLoxoPlacementId ? `loxo_${activeLoxoPlacementId}` : null);
    if (currentLoxoId) {
      fetch('/api/loxo/drafts', {
        method: 'PUT', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ id: currentLoxoId, updates: { status: 'submitted' } }),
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
      await emailjs.send(
        process.env.NEXT_PUBLIC_EMAILJS_SERVICE_ID!,
        process.env.NEXT_PUBLIC_EMAILJS_TEMPLATE_ID!,
        { to_email: 'adrianr@eggersesearch.com', cc_emails: '', subject: `New invoice awaiting review — ${candidate}`, content: notificationHtml, reply_to: 'samayb@eggersesearch.com' },
        { publicKey: process.env.NEXT_PUBLIC_EMAILJS_PUBLIC_KEY! }
      );
      showToast('Invoice submitted. Adrian has been notified.', 'success');
    } catch { showToast('Submitted (notification may not have sent)', 'error'); }
    finally { setSubmitting(false); }
  }, [activeInvoice, commissions, editableHtml, activeLoxoId, activeLoxoPlacementId, userName, showToast]);

  // ── Approve + send ────────────────────────────────────────────────
  const handleApprove = useCallback(() => {
    if (!activeInvoice || !email) return;
    setModalOpen(true);
  }, [activeInvoice, email]);

  const confirmSend = useCallback(async () => {
    if (!activeInvoice || !email) return;
    setModalOpen(false); setSending(true);
    try {
      const invoiceForSend: PlacementInvoice = {
        ...activeInvoice, status: 'approved',
        approvedAt: new Date().toISOString(), approvedBy: userUsername,
      };
      const allCc = extraCc.trim() ? [...email.ccEmails, extraCc.trim()] : email.ccEmails;
      const htmlContent   = (activeInvoice as any).overrideHtml || editableHtml;
      const replyTo       = activeInvoice.recruiters[0]?.email || email.toEmail;
      const allRecipients = [email.toEmail, ...allCc].filter(Boolean).filter((a, i, arr) => arr.indexOf(a) === i);

      await emailjs.send(
        process.env.NEXT_PUBLIC_EMAILJS_SERVICE_ID!,
        process.env.NEXT_PUBLIC_EMAILJS_TEMPLATE_ID!,
        { to_email: allRecipients.join(', '), cc_emails: '', subject: email.subject, content: htmlContent, reply_to: replyTo },
        { publicKey: process.env.NEXT_PUBLIC_EMAILJS_PUBLIC_KEY! }
      );

      const calAmount =
        invoiceForSend.contractType === 'contingent' ? invoiceForSend.contingent.invoiceAmount
        : invoiceForSend.contractType === 'retained'  ? invoiceForSend.retained.invoiceAmount : 0;
      generateAndDownloadICS(invoiceForSend, calAmount);

      // Tracker — commissions correctly in dep array
      fetch('/api/tracker/append', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ invoice: invoiceForSend, commissions }),
      }).then((r) => r.json()).then((d) => {
        if (d.ok) console.log('[tracker] appended at', d.range);
        else if (d.skipped) console.log('[tracker] skipped:', d.reason);
        else console.warn('[tracker] failed:', d.error);
      }).catch((e) => console.warn('[tracker] error:', e));

      // Mark draft as approved
      const currentLoxoId = activeLoxoId ?? (activeLoxoPlacementId ? `loxo_${activeLoxoPlacementId}` : null);
      if (currentLoxoId) {
        fetch('/api/loxo/drafts', {
          method: 'PUT', headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ id: currentLoxoId, updates: { status: 'approved' } }),
        }).catch(console.warn);
        setLoxoDrafts((prev) => prev.map((d) => d.id === currentLoxoId ? { ...d, status: 'approved' as const } : d));
      }

      const sentTo = [email.toEmail, ...allCc];
      showToast(`Sent to ${sentTo.length} recipient(s)`, 'success');
      setExtraCc('');
      setActiveInvoice(invoiceForSend);
      if (!activeOneDriveId && !activeLoxoId && !activeLoxoPlacementId) {
        setInvoices((prev) => prev.map((i) => (i.id === activeInvoice.id ? invoiceForSend : i)));
      }
      appendLogEntry(buildLogEntry(invoiceForSend, sentTo, activeOneDriveId ? 'onedrive' : 'upload'));
    } catch (err: any) {
      showToast(err?.text || err?.message || 'Send failed', 'error');
    } finally { setSending(false); }
  }, [activeInvoice, email, editableHtml, extraCc, activeOneDriveId, activeLoxoId, activeLoxoPlacementId, userUsername, commissions, showToast, appendLogEntry]);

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
          onLoxoLoadMore={() => loadLoxoPlacements(loxoScrollId)}
          onLoxoPlacementsRefresh={() => loadLoxoPlacements(null)}
          // Local uploads
          invoices={invoices} activeLocalId={activeId}
          onLocalSelect={handleLocalSelect} onDelete={handleDelete}
          onUpload={handleFileUpload} fileInputRef={fileInputRef}
          isSubmitter={isSubmitter}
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
              pendingLoxoCount={loxoDrafts.filter((d) => d.status === 'pending').length}
              loxoPlacementsCount={loxoPlacements.length}
            />
          ) : (
            <PreviewPanel
              invoice={activeInvoice} email={email}
              editableHtml={editableHtml} onEditableHtmlChange={setEditableHtml}
              isEditing={isEditingPreview}
              onToggleEdit={() => setIsEditingPreview((v) => !v)}
              onMarkEdited={() => { userHasEdited.current = true; }}
              canEdit={isSubmitter ? invoiceStatus === 'draft' : isApprover && invoiceStatus !== 'approved'}
              isLoxoSource={isLoxoSource}
            />
          )}
        </main>

        <aside className="border-l border-[var(--border)] bg-[var(--bg)] overflow-y-auto">
          {activeInvoice && email && (
            <>
              <div className="p-4 border-b border-[var(--border)]">
                <CommissionEditor
                  recruiters={activeInvoice.recruiters} commissions={commissions}
                  onChange={(c) => { userHasEdited.current = false; setCommissions(c); }}
                  readOnly={invoiceStatus === 'approved'}
                />
              </div>
              {isApprover ? (
                <ApprovePanel invoice={activeInvoice} email={email} sending={sending} onApprove={handleApprove} />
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
            <p className="text-[13px] text-[var(--gray-dk)] mb-4 leading-relaxed">
              Email will go to <strong>{email.toEmail}</strong> with <strong>{email.ccEmails.length}</strong> CC&apos;d.
            </p>
            <div className="mb-4">
              <label className="block text-[11px] font-semibold text-[var(--gray)] mb-1 uppercase tracking-[.07em]">Add extra CC (optional)</label>
              <input type="email" placeholder="another@example.com" value={extraCc}
                onChange={(e) => setExtraCc(e.target.value)}
                className="w-full border border-[var(--border)] rounded-md px-3 py-[6px] text-[13px] outline-none focus:border-[var(--blue)]" />
              <div className="text-[10px] text-[var(--gray)] mt-1">Already CC&apos;d: {email.ccEmails.join(', ') || 'none'}</div>
            </div>
            <div className="flex items-start gap-2 mb-4 px-3 py-2 rounded-md bg-[var(--blue-lt)] border border-[var(--border)]">
              <span className="text-[14px] mt-[1px]">📅</span>
              <div className="text-[11px] text-[var(--gray-dk)] leading-relaxed">A <strong>calendar invite (.ics)</strong> will download automatically.</div>
            </div>
            <div className="flex gap-2 justify-end">
              <button onClick={() => setModalOpen(false)}
                className="px-4 py-[6px] text-[13px] rounded-md border border-[var(--border)] bg-white hover:bg-[var(--bg)]">Cancel</button>
              <button onClick={confirmSend}
                className="px-4 py-[6px] text-[13px] rounded-md bg-[var(--blue)] text-white hover:opacity-90">Approve &amp; Send</button>
            </div>
          </div>
        </Modal>
      )}

      {toast && <Toast message={toast.message} type={toast.type} />}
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
  onLoxoLoadMore: () => void; onLoxoPlacementsRefresh: () => void;
  invoices: PlacementInvoice[]; activeLocalId: string;
  onLocalSelect: (id: string) => void; onDelete: (id: string) => void;
  onUpload: (file: File) => void; fileInputRef: React.RefObject<HTMLInputElement>;
  isSubmitter: boolean;
}

function SidebarPanel(p: SidebarPanelProps) {
  const pendingDraftCount = p.loxoDrafts.filter((d) => d.status === 'pending').length;
  // Only show placements where the invoice hasn't been sent yet
  const unsentPlacements = p.loxoPlacements.filter((placement) => {
    const draft = p.draftsByPlacementId.get(placement.id);
    return draft?.status !== 'approved';
  });
  const hasMore = p.loxoPage !== null;

  return (
    <div className="border-r border-[var(--border)] bg-white overflow-y-auto flex flex-col h-full text-left">

      {/* ── Loxo Placements (historical) ─────────────────────────── */}
      <div className="px-[14px] pt-3 pb-2 flex items-center justify-between flex-shrink-0">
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

      {p.loxoPlacementsLoading && p.loxoPlacements.length === 0 && (
        <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">Loading placements…</p>
      )}
      {p.loxoPlacementsError && (
        <p className="px-[14px] pb-2 text-[11px] text-[var(--red)] leading-relaxed">{p.loxoPlacementsError}</p>
      )}
      {!p.loxoPlacementsLoading && !p.loxoPlacementsError && unsentPlacements.length === 0 && (
        <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">No placements found in Loxo.</p>
      )}

      {unsentPlacements.map((placement) => {
        const isActive  = placement.id === p.activeLoxoPlacementId;
        const draft     = p.draftsByPlacementId.get(placement.id);
        const isLoading = p.loadingLoxoDetail && isActive;
        const status    = draft?.status ?? 'new';

        return (
          <button key={placement.id} onClick={() => p.onLoxoPlacementSelect(placement)}
            disabled={p.loadingLoxoDetail}
            className={`w-full flex items-start gap-[9px] px-[14px] py-[9px] border-l-[3px] text-left transition-all flex-shrink-0 disabled:opacity-60
              ${isActive ? 'bg-[var(--blue-lt)] border-[var(--blue)]' : 'border-transparent hover:bg-[var(--bg)]'}`}>
            {/* Status indicator */}
            <div className={`flex-shrink-0 mt-[3px] w-[14px] h-[14px] rounded-full flex items-center justify-center text-[8px]
              ${isLoading            ? 'bg-[var(--border)] animate-pulse'
              : status === 'approved' ? 'bg-[var(--green-lt)]'
              : status === 'submitted'? 'bg-[#FFF3E0]'
              : status === 'pending'  ? 'bg-[#FFF8E1]'
              : 'bg-[var(--bg)] border border-[var(--border)]'}`}>
              {!isLoading && (status === 'approved' ? '✓' : status === 'submitted' ? '→' : status === 'pending' ? '●' : '')}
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
                    Start: {new Date(placement.startDate).toLocaleDateString()}
                  </span>
                )}
                {placement.salary > 0 && (
                  <span className="text-[9px] text-[var(--gray)]">
                    ${Math.round(placement.salary / 1000)}k
                  </span>
                )}
              </div>
            </div>
            {draft && <StatusBadge status={draft.status} />}
            {!draft && (
              <span className="text-[9px] text-[var(--gray)] flex-shrink-0 mt-[2px]">
                {isLoading ? 'loading…' : 'click to fill'}
              </span>
            )}
          </button>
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
      {!p.oneDriveLoading && p.oneDriveFiles.length === 0 && !p.oneDriveError && (
        <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">No files in folder.</p>
      )}
      {p.oneDriveFiles.map((file) => {
        const active = file.id === p.activeOneDriveId;
        const prior  = p.logByFileId.get(file.id);
        return (
          <button key={file.id} onClick={() => p.onOneDriveSelect(file)}
            className={`w-full flex items-center gap-[9px] px-[14px] py-[9px] border-l-[3px] text-left transition-all flex-shrink-0
              ${active ? 'bg-[var(--blue-lt)] border-[var(--blue)]' : 'border-transparent hover:bg-[var(--bg)]'}`}>
            <div className="flex-1 min-w-0">
              <div className="text-[11px] font-semibold text-[var(--text)] truncate">{file.name.replace(/\.xlsx?$/i, '')}</div>
              <div className="text-[10px] text-[var(--gray-dk)] truncate">
                {prior ? `Sent ${new Date(prior.approvedAt).toLocaleDateString()}` : 'OneDrive'}
              </div>
            </div>
            {prior && (
              <span className="flex items-center justify-center flex-shrink-0 w-[18px] h-[18px] rounded-full" style={{ background: 'var(--green-lt)' }}>
                <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="var(--green)" strokeWidth="3.5" strokeLinecap="round" strokeLinejoin="round"><polyline points="20 6 9 17 4 12" /></svg>
              </span>
            )}
          </button>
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
      <div className="pb-4">
        {p.invoices.length === 0 ? (
          <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">No invoices yet.</p>
        ) : (
          p.invoices.map((inv) => {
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
                <button type="button" onClick={() => p.onDelete(inv.id)} title="Delete"
                  className="opacity-0 group-hover:opacity-100 text-[var(--gray)] hover:text-[var(--red)] px-1">✕</button>
              </div>
            );
          })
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
function PreviewPanel({ invoice, email, editableHtml, onEditableHtmlChange, isEditing, onToggleEdit, onMarkEdited, canEdit, isLoxoSource }: {
  invoice: PlacementInvoice; email: ReturnType<typeof buildEmail> | null;
  editableHtml: string; onEditableHtmlChange: (v: string) => void;
  isEditing: boolean; onToggleEdit: () => void; onMarkEdited: () => void;
  canEdit: boolean; isLoxoSource: boolean;
}) {
  if (!email) return null;
  const editableRef = useRef<HTMLDivElement>(null);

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
  const invoiceAmount =
    invoice.contractType === 'contingent' ? invoice.contingent.invoiceAmount
    : invoice.contractType === 'retained'  ? invoice.retained.invoiceAmount : 0;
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
function ApprovePanel({ invoice, email, sending, onApprove }: {
  invoice: PlacementInvoice; email: ReturnType<typeof buildEmail>; sending: boolean; onApprove: () => void;
}) {
  const recipients = buildRecipientList(invoice);
  const { to, cc } = splitToCc(recipients);
  const status     = (invoice.status as string) || 'draft';
  const invoiceAmount =
    invoice.contractType === 'contingent' ? invoice.contingent.invoiceAmount
    : invoice.contractType === 'retained'  ? invoice.retained.invoiceAmount : 0;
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
      <button onClick={onApprove} disabled={sending || status === 'approved'}
        className="w-full py-2 text-[13px] font-semibold rounded-md bg-[var(--blue)] text-white hover:opacity-90 disabled:opacity-50 disabled:cursor-not-allowed">
        {status === 'approved' ? '✓ Approved & Sent' : sending ? 'Sending…' : 'Approve & Send Invoice'}
      </button>
      {email.subject && (
        <div className="text-[10px] text-[var(--gray)] mt-2 text-center truncate" title={email.subject}>
          Subject: {email.subject}
        </div>
      )}
    </div>
  );
}