'use client';

// app/invoices/page.tsx
// Submitters (Aaron/Jason): upload or pick Loxo draft → review → submit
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

// ── Loxo draft type ───────────────────────────────────────────────────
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
  const endDate = `${endDateObj.getFullYear()}${String(endDateObj.getMonth() + 1).padStart(2, '0')}${String(endDateObj.getDate()).padStart(2, '0')}`;
  const now     = toICSTimestamp(new Date());
  const uid     = `ees-placement-${invoice.id}-${Date.now()}@eggersesearch.com`;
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
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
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
function CommissionEditor({
  recruiters, commissions, onChange, readOnly,
}: {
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

  // Loxo drafts
  const [loxoDrafts, setLoxoDrafts]             = useState<LoxoDraft[]>([]);
  const [loxoDraftsLoading, setLoxoDraftsLoading] = useState(false);
  const [activeLoxoId, setActiveLoxoId]         = useState<string | null>(null);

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

  // ── Reset commissions when active invoice changes ─────────────────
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
      if (!res.ok) { const err = await res.json().catch(() => ({})); throw new Error(err.error || `Failed (${res.status})`); }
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
    } catch { /* silently ignore — loxo may not be configured yet */ }
    finally { setLoxoDraftsLoading(false); }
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
    loadLog();
  }, [loadOneDriveFiles, loadLoxoDrafts, loadLog]);

  const appendLogEntry = useCallback(async (entry: LogEntry) => {
    setLogEntries((prev) => [...prev, entry]);
    try {
      const res = await fetch('/api/log', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(entry),
      });
      if (!res.ok) throw new Error(`log write failed (${res.status})`);
    } catch (err) {
      console.warn('[appendLogEntry] reverting:', err);
      setLogEntries((prev) => prev.filter((e) => e !== entry));
    }
  }, []);

  // ── Selection handlers ────────────────────────────────────────────
  const handleLocalSelect = useCallback((id: string) => {
    const inv = invoices.find((i) => i.id === id) || null;
    setActiveId(id);
    setActiveOneDriveId(null);
    setActiveLoxoId(null);
    setActiveInvoice(inv);
    setIsEditingPreview(false);
  }, [invoices]);

  const handleOneDriveSelect = useCallback(async (file: OneDriveFile) => {
    setActiveOneDriveId(file.id);
    setActiveId('');
    setActiveLoxoId(null);
    setFetchingFile(true);
    setActiveInvoice(null);
    setIsEditingPreview(false);
    try {
      const res = await fetch(`/api/onedrive/file?id=${encodeURIComponent(file.id)}`);
      if (!res.ok) throw new Error(`Failed to fetch file (${res.status})`);
      const json = await res.json();
      if (!json.data) throw new Error('No file data returned from OneDrive');
      const binary = atob(json.data);
      const bytes  = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
      const wb     = XLSX.read(bytes, { type: 'array' });
      const result = extractFromWorkbook(wb, file.name);
      const inv: PlacementInvoice = { ...(result.invoice as PlacementInvoice), id: `od-${file.id}`, fileId: file.id };
      setActiveInvoice(inv);
      showToast(
        result.warnings.length > 0 ? `Extracted with ${result.warnings.length} warning(s)` : `Extracted (${Math.round(result.confidence * 100)}% confidence)`,
        result.warnings.length > 0 ? 'error' : 'success'
      );
    } catch (err) {
      console.error(err);
      showToast('Could not load this OneDrive file', 'error');
    } finally { setFetchingFile(false); }
  }, [showToast]);

  // ── Loxo draft → load into preview ───────────────────────────────
  const handleLoxoSelect = useCallback((draft: LoxoDraft) => {
    setActiveLoxoId(draft.id);
    setActiveId('');
    setActiveOneDriveId(null);
    setIsEditingPreview(false);
    userHasEdited.current = false;

    // Merge draft data into a full PlacementInvoice with safe defaults
    const base = emptyInvoice();
    const inv: PlacementInvoice = {
      ...base,
      ...(draft.invoiceData as PlacementInvoice),
      id:       draft.id,
      fileName: `Loxo placement #${draft.placementId}`,
      status:   draft.status === 'pending' ? 'draft' : draft.status as any,
    };
    setActiveInvoice(inv);
    showToast(`Loaded: ${draft.candidateFullName || 'Loxo draft'}`, 'success');
  }, [showToast]);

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
        setInvoices((prev) => [inv, ...prev]);
        setActiveId(inv.id);
        setActiveOneDriveId(null);
        setActiveLoxoId(null);
        setActiveInvoice(inv);
        setIsEditingPreview(false);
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

  // ── Submit (submitter flow) ───────────────────────────────────────
  const handleSubmitForApproval = useCallback(() => {
    if (activeInvoice) setSubmitModalOpen(true);
  }, [activeInvoice]);

  const confirmSubmit = useCallback(async () => {
    if (!activeInvoice) return;
    setSubmitModalOpen(false);
    setSubmitting(true);

    const updated: PlacementInvoice = {
      ...activeInvoice,
      status: 'submitted',
      ...(commissions.length > 0 ? { commissions } as any : {}),
      ...(userHasEdited.current ? { overrideHtml: editableHtml } as any : {}),
    };
    setActiveInvoice(updated);
    setInvoices((prev) => prev.map((i) => (i.id === activeInvoice.id ? updated : i)));

    // Mark Loxo draft as submitted
    if (activeLoxoId) {
      fetch('/api/loxo/drafts', {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ id: activeLoxoId, updates: { status: 'submitted' } }),
      }).catch(console.warn);
      setLoxoDrafts((prev) => prev.map((d) => d.id === activeLoxoId ? { ...d, status: 'submitted' as const } : d));
    }

    try {
      await fetch('/api/invoices/submit', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          invoiceId: activeInvoice.id,
          candidateName: activeInvoice.candidateFullName,
          institutionName: activeInvoice.institutionName,
          fileName: activeInvoice.fileName,
          submittedBy: userName,
        }),
      });

      const candidate   = activeInvoice.candidateFullName || 'a new candidate';
      const institution = activeInvoice.institutionName   || 'a client bank';
      const position    = activeInvoice.newPosition       || '';
      const appUrl      = process.env.NEXT_PUBLIC_APP_URL || '';
      const reviewUrl   = appUrl ? `${appUrl.replace(/\/$/, '')}/invoices` : '';

      const notificationHtml = `<div style="font-family:Arial,sans-serif;font-size:14px;color:#1F1F1C;max-width:560px;">
<p>Hi Adrian,</p>
<p><strong>${userName}</strong> has submitted a new placement invoice for your review.</p>
<table cellpadding="3"><tr><td style="color:#666;padding-right:14px;">Candidate:</td><td><strong>${candidate}</strong></td></tr>
<tr><td style="color:#666;">Position:</td><td>${position}</td></tr>
<tr><td style="color:#666;">Institution:</td><td>${institution}</td></tr></table>
${reviewUrl ? `<p><a href="${reviewUrl}" style="display:inline-block;padding:9px 18px;background:#1F4F8A;color:#fff;text-decoration:none;border-radius:6px;font-weight:600;font-size:13px;">Open Review Portal →</a></p>` : ''}
</div>`;

      await emailjs.send(
        process.env.NEXT_PUBLIC_EMAILJS_SERVICE_ID!,
        process.env.NEXT_PUBLIC_EMAILJS_TEMPLATE_ID!,
        { to_email: 'adrianr@eggersesearch.com', cc_emails: '', subject: `New invoice awaiting review — ${candidate}`, content: notificationHtml, reply_to: 'samayb@eggersesearch.com' },
        { publicKey: process.env.NEXT_PUBLIC_EMAILJS_PUBLIC_KEY! }
      );
      showToast('Invoice submitted. Adrian has been notified.', 'success');
    } catch {
      showToast('Submitted (notification may not have sent)', 'error');
    } finally { setSubmitting(false); }
  }, [activeInvoice, commissions, editableHtml, activeLoxoId, userName, showToast]);

  // ── Approve + send (approver flow) ────────────────────────────────
  // NOTE: toEmail is always Aaron's hardcoded address — no external emails
  const handleApprove = useCallback(() => {
    if (!activeInvoice || !email) return;
    setModalOpen(true);
  }, [activeInvoice, email]);

  const confirmSend = useCallback(async () => {
    if (!activeInvoice || !email) return;
    setModalOpen(false);
    setSending(true);
    try {
      const invoiceForSend: PlacementInvoice = {
        ...activeInvoice,
        status:     'approved',
        approvedAt: new Date().toISOString(),
        approvedBy: userUsername,
      };

      const allCc = extraCc.trim() ? [...email.ccEmails, extraCc.trim()] : email.ccEmails;
      const htmlContent   = (activeInvoice as any).overrideHtml || editableHtml;
      const replyTo       = activeInvoice.recruiters[0]?.email || email.toEmail;
      const allRecipients = [email.toEmail, ...allCc]
        .filter(Boolean)
        .filter((a, i, arr) => arr.indexOf(a) === i);

      await emailjs.send(
        process.env.NEXT_PUBLIC_EMAILJS_SERVICE_ID!,
        process.env.NEXT_PUBLIC_EMAILJS_TEMPLATE_ID!,
        { to_email: allRecipients.join(', '), cc_emails: '', subject: email.subject, content: htmlContent, reply_to: replyTo },
        { publicKey: process.env.NEXT_PUBLIC_EMAILJS_PUBLIC_KEY! }
      );

      // Calendar invite
      const calAmount =
        invoiceForSend.contractType === 'contingent' ? invoiceForSend.contingent.invoiceAmount
        : invoiceForSend.contractType === 'retained'  ? invoiceForSend.retained.invoiceAmount
        : 0;
      generateAndDownloadICS(invoiceForSend, calAmount);

      // Tracker — FIX: commissions now correctly in closure via dep array
      fetch('/api/tracker/append', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ invoice: invoiceForSend, commissions }),
      })
        .then((r) => r.json())
        .then((d) => {
          if (d.ok) console.log('[tracker] appended at', d.range);
          else if (d.skipped) console.log('[tracker] skipped:', d.reason);
          else console.warn('[tracker] failed:', d.error);
        })
        .catch((err) => console.warn('[tracker] error:', err));

      // Mark Loxo draft approved
      if (activeLoxoId) {
        fetch('/api/loxo/drafts', {
          method: 'PUT',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ id: activeLoxoId, updates: { status: 'approved' } }),
        }).catch(console.warn);
        setLoxoDrafts((prev) => prev.map((d) => d.id === activeLoxoId ? { ...d, status: 'approved' as const } : d));
      }

      const sentTo = [email.toEmail, ...allCc];
      showToast(`Sent to ${sentTo.length} recipient(s)`, 'success');
      setExtraCc('');
      setActiveInvoice(invoiceForSend);
      if (!activeOneDriveId && !activeLoxoId) {
        setInvoices((prev) => prev.map((i) => (i.id === activeInvoice.id ? invoiceForSend : i)));
      }
      appendLogEntry(buildLogEntry(invoiceForSend, sentTo, activeOneDriveId ? 'onedrive' : 'upload'));
    } catch (err: any) {
      showToast(err?.text || err?.message || 'Send failed', 'error');
    } finally { setSending(false); }
  // FIX: commissions added to dep array so tracker always gets the current value
  }, [activeInvoice, email, editableHtml, extraCc, activeOneDriveId, activeLoxoId, userUsername, commissions, showToast, appendLogEntry]);

  const invoiceStatus = (activeInvoice?.status as string) || 'draft';

  return (
    <div className="h-screen flex flex-col overflow-hidden">
      {/* Header */}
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
          <button
            onClick={async () => { await fetch('/api/auth/logout', { method: 'POST' }); window.location.href = '/login'; }}
            className="text-[12px] text-[var(--gray-dk)] hover:text-[var(--text)] px-3 py-1 rounded border border-[var(--border)] bg-white">
            Sign out
          </button>
        </div>
      </header>

      <div className="flex-1 grid overflow-hidden" style={{ gridTemplateColumns: '220px 1fr 260px' }}>
        {/* Sidebar */}
        <SidebarPanel
          oneDriveFiles={oneDriveFiles} oneDriveLoading={oneDriveLoading}
          oneDriveError={oneDriveError} activeOneDriveId={activeOneDriveId}
          onOneDriveSelect={handleOneDriveSelect} onRefresh={loadOneDriveFiles}
          logByFileId={logByFileId}
          loxoDrafts={loxoDrafts} loxoDraftsLoading={loxoDraftsLoading}
          activeLoxoId={activeLoxoId} onLoxoSelect={handleLoxoSelect}
          onLoxoRefresh={loadLoxoDrafts}
          invoices={invoices} activeLocalId={activeId}
          onLocalSelect={handleLocalSelect} onDelete={handleDelete}
          onUpload={handleFileUpload} fileInputRef={fileInputRef}
          isSubmitter={isSubmitter}
        />

        {/* Preview */}
        <main className="overflow-y-auto bg-white">
          {fetchingFile ? (
            <div className="p-8 text-center text-[var(--gray)]">Loading…</div>
          ) : !activeInvoice ? (
            <EmptyState
              onPickFile={() => fileInputRef.current?.click()}
              isSubmitter={isSubmitter}
              pendingLoxoCount={loxoDrafts.filter((d) => d.status === 'pending').length}
            />
          ) : (
            <PreviewPanel
              invoice={activeInvoice} email={email}
              editableHtml={editableHtml} onEditableHtmlChange={setEditableHtml}
              isEditing={isEditingPreview}
              onToggleEdit={() => setIsEditingPreview((v) => !v)}
              onMarkEdited={() => { userHasEdited.current = true; }}
              canEdit={isSubmitter ? invoiceStatus === 'draft' : isApprover && invoiceStatus !== 'approved'}
              isLoxoDraft={!!activeLoxoId}
            />
          )}
        </main>

        {/* Right panel */}
        <aside className="border-l border-[var(--border)] bg-[var(--bg)] overflow-y-auto">
          {activeInvoice && email && (
            <>
              <div className="p-4 border-b border-[var(--border)]">
                <CommissionEditor
                  recruiters={activeInvoice.recruiters}
                  commissions={commissions}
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

      {/* Submit modal */}
      {submitModalOpen && activeInvoice && (
        <Modal onClose={() => setSubmitModalOpen(false)}>
          <div className="p-5 max-w-md">
            <h3 className="text-[16px] font-semibold mb-2">Submit for approval?</h3>
            <p className="text-[13px] text-[var(--gray-dk)] mb-4 leading-relaxed">
              This will submit <strong>{activeInvoice.candidateFullName || 'this invoice'}</strong>&apos;s
              placement invoice for Adrian&apos;s review.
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

      {/* Approve modal */}
      {modalOpen && email && activeInvoice && (
        <Modal onClose={() => setModalOpen(false)}>
          <div className="p-5 max-w-md">
            <h3 className="text-[16px] font-semibold mb-2">Approve and send invoice?</h3>
            <p className="text-[13px] text-[var(--gray-dk)] mb-4 leading-relaxed">
              Email will be sent to <strong>{email.toEmail}</strong> with <strong>{email.ccEmails.length}</strong> CC&apos;d.
            </p>
            <div className="mb-4">
              <label className="block text-[11px] font-semibold text-[var(--gray)] mb-1 uppercase tracking-[.07em]">
                Add extra CC (optional)
              </label>
              <input type="email" placeholder="another@example.com" value={extraCc}
                onChange={(e) => setExtraCc(e.target.value)}
                className="w-full border border-[var(--border)] rounded-md px-3 py-[6px] text-[13px] outline-none focus:border-[var(--blue)]" />
              <div className="text-[10px] text-[var(--gray)] mt-1">
                Already CC&apos;d: {email.ccEmails.join(', ') || 'none'}
              </div>
            </div>
            <div className="flex items-start gap-2 mb-4 px-3 py-2 rounded-md bg-[var(--blue-lt)] border border-[var(--border)]">
              <span className="text-[14px] mt-[1px]">📅</span>
              <div className="text-[11px] text-[var(--gray-dk)] leading-relaxed">
                A <strong>calendar invite (.ics)</strong> will download automatically.
              </div>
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
  activeLoxoId: string | null; onLoxoSelect: (d: LoxoDraft) => void; onLoxoRefresh: () => void;
  invoices: PlacementInvoice[]; activeLocalId: string;
  onLocalSelect: (id: string) => void; onDelete: (id: string) => void;
  onUpload: (file: File) => void; fileInputRef: React.RefObject<HTMLInputElement>;
  isSubmitter: boolean;
}

function SidebarPanel(p: SidebarPanelProps) {
  const pendingCount = p.loxoDrafts.filter((d) => d.status === 'pending').length;

  return (
    <div className="border-r border-[var(--border)] bg-white overflow-y-auto flex flex-col h-full">

      {/* ── Loxo auto-fills ──────────────────────────────────────── */}
      <div className="px-[14px] pt-3 pb-2 flex items-center justify-between flex-shrink-0">
        <div className="flex items-center gap-1">
          <div className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray-dk)]">
            Loxo Auto-fills
          </div>
          {pendingCount > 0 && (
            <span className="flex items-center justify-center w-[16px] h-[16px] rounded-full bg-[var(--blue)] text-white text-[9px] font-bold">
              {pendingCount}
            </span>
          )}
        </div>
        <button type="button" onClick={p.onLoxoRefresh} className="text-[10px] text-[var(--blue)] hover:underline">Refresh</button>
      </div>

      {p.loxoDraftsLoading && (
        <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">Loading…</p>
      )}
      {!p.loxoDraftsLoading && p.loxoDrafts.length === 0 && (
        <p className="px-[14px] pb-3 text-[11px] text-[var(--gray)] leading-relaxed">
          Drafts appear here automatically when a candidate is placed in Loxo.
        </p>
      )}

      {p.loxoDrafts.map((draft) => {
        const active = draft.id === p.activeLoxoId;
        return (
          <button key={draft.id} onClick={() => p.onLoxoSelect(draft)}
            className={`w-full flex items-start gap-[9px] px-[14px] py-[9px] border-l-[3px] text-left transition-all flex-shrink-0
              ${active ? 'bg-[var(--blue-lt)] border-[var(--blue)]' : 'border-transparent hover:bg-[var(--bg)]'}`}>
            <div className={`flex-shrink-0 mt-[2px] w-[16px] h-[16px] rounded-full flex items-center justify-center text-[8px] font-bold
              ${draft.status === 'pending' ? 'bg-[#FFF8E1] text-[#F57F17]' : 'bg-[var(--green-lt)] text-[var(--green)]'}`}>
              {draft.status === 'pending' ? '●' : '✓'}
            </div>
            <div className="flex-1 min-w-0">
              <div className="text-[11px] font-semibold text-[var(--text)] truncate">
                {draft.candidateFullName || `Placement #${draft.placementId}`}
              </div>
              <div className="text-[10px] text-[var(--gray-dk)] truncate">{draft.institutionName || '—'}</div>
              <div className="flex items-center gap-2 mt-[2px]">
                <span className="text-[9px] text-[var(--gray)]">
                  {new Date(draft.createdAt).toLocaleDateString()}
                </span>
                {draft.invoiceAmount > 0 && (
                  <span className="text-[9px] font-semibold text-[var(--blue)]">
                    ${Math.round(draft.invoiceAmount).toLocaleString()}
                  </span>
                )}
              </div>
            </div>
            <StatusBadge status={draft.status} />
          </button>
        );
      })}

      {/* ── OneDrive ─────────────────────────────────────────────── */}
      <div className="px-[14px] pt-3 pb-2 flex items-center justify-between border-t border-[var(--border)] mt-1 flex-shrink-0">
        <div className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray-dk)]">
          EES Placements (OneDrive)
        </div>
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
                <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="var(--green)" strokeWidth="3.5" strokeLinecap="round" strokeLinejoin="round">
                  <polyline points="20 6 9 17 4 12" />
                </svg>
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
          <p className="px-[14px] pb-2 text-[11px] text-[var(--gray)]">No invoices yet. Upload an .xlsx form.</p>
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
function EmptyState({ onPickFile, isSubmitter, pendingLoxoCount }: {
  onPickFile: () => void; isSubmitter: boolean; pendingLoxoCount: number;
}) {
  return (
    <div className="h-full flex items-center justify-center text-center p-8">
      <div>
        {pendingLoxoCount > 0 && (
          <div className="mb-4 px-4 py-3 rounded-lg bg-[#FFF8E1] border border-[#FFE082] text-[13px] text-[#F57F17] font-medium">
            ✦ {pendingLoxoCount} Loxo auto-filled {pendingLoxoCount === 1 ? 'draft' : 'drafts'} ready to review
          </div>
        )}
        <div className="text-[14px] text-[var(--text)] font-semibold mb-2">
          {isSubmitter ? 'Upload an invoice to get started' : 'Select an invoice to review'}
        </div>
        <div className="text-[12px] text-[var(--gray-dk)] mb-4 max-w-sm mx-auto">
          {isSubmitter
            ? 'Upload an Excel placement form or select a Loxo auto-fill from the sidebar.'
            : 'Pick a submitted invoice from the sidebar, load from OneDrive, or review a Loxo draft.'}
        </div>
        {isSubmitter && (
          <button onClick={onPickFile} className="px-4 py-2 text-[12px] rounded-md bg-[var(--blue)] text-white hover:opacity-90">
            Upload .xlsx
          </button>
        )}
      </div>
    </div>
  );
}

// ── Preview panel ─────────────────────────────────────────────────────
function PreviewPanel({ invoice, email, editableHtml, onEditableHtmlChange, isEditing, onToggleEdit, onMarkEdited, canEdit, isLoxoDraft }: {
  invoice: PlacementInvoice;
  email: ReturnType<typeof buildEmail> | null;
  editableHtml: string;
  onEditableHtmlChange: (v: string) => void;
  isEditing: boolean;
  onToggleEdit: () => void;
  onMarkEdited: () => void;
  canEdit: boolean;
  isLoxoDraft: boolean;
}) {
  if (!email) return null;
  const editableRef = useRef<HTMLDivElement>(null);

  function handleToggleEdit() {
    if (!isEditing) {
      onToggleEdit();
    } else {
      if (editableRef.current) {
        onMarkEdited();
        onEditableHtmlChange(editableRef.current.innerHTML);
      }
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
      {isLoxoDraft && (
        <div className="mb-3 px-3 py-2 rounded-md bg-[#FFF8E1] border border-[#FFE082] flex items-center gap-2">
          <span className="text-[13px]">✦</span>
          <div className="text-[11px] text-[#E65100] leading-relaxed">
            <strong>Auto-filled from Loxo</strong> — review all fields before submitting.
          </div>
        </div>
      )}
      <div className="mb-3 flex items-start justify-between">
        <div className="flex-1 min-w-0">
          <div className="text-[10px] font-semibold uppercase tracking-[.08em] text-[var(--gray)]">Email Preview</div>
          <div className="text-[14px] font-semibold text-[var(--text)] mt-1 truncate">{email.subject}</div>
          <div className="text-[11px] text-[var(--gray-dk)] mt-1">To: {email.toEmail}</div>
          {email.ccEmails.length > 0 && (
            <div className="text-[11px] text-[var(--gray-dk)]">Cc: {email.ccEmails.join(', ')}</div>
          )}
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
          <span className="text-[var(--gray)]">Source</span><span>{isLoxoDraft ? '✦ Loxo auto-fill' : 'Manual upload'}</span>
        </div>
      </details>
    </div>
  );
}

// ── Submit panel ──────────────────────────────────────────────────────
function SubmitPanel({ invoice, email, submitting, onSubmit }: {
  invoice: PlacementInvoice; email: ReturnType<typeof buildEmail>; submitting: boolean; onSubmit: () => void;
}) {
  const status     = (invoice.status as string) || 'draft';
  const canSubmit  = status === 'draft';
  const invoiceAmount =
    invoice.contractType === 'contingent' ? invoice.contingent.invoiceAmount
    : invoice.contractType === 'retained'  ? invoice.retained.invoiceAmount
    : 0;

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
          : submitting ? 'Submitting…'
          : 'Submit for Approval'}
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
    : invoice.contractType === 'retained'  ? invoice.retained.invoiceAmount
    : 0;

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
              const label =
                r.role === 'cc_default'   ? 'Default CC'
                : r.role === 'cc_recruiter' ? 'Recruiter'
                : 'Extra CC';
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