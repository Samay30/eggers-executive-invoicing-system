'use client';
// app/account/page.tsx
// Signed-in self-service: change your password. Guarded by useAuth (the
// /api/auth/change-password route also enforces a valid session server-side).

import { useState, FormEvent } from 'react';
import { useAuth, AuthLoadingScreen } from '@/hooks/useAuth';

const MIN_LENGTH = 10;

const inputClass =
  'w-full px-3 py-[9px] rounded-[8px] text-[14px] text-[var(--text)] border border-[var(--border)] outline-none transition-all';

function focusStyle(e: React.FocusEvent<HTMLInputElement>) {
  e.target.style.borderColor = 'var(--blue-mid)';
  e.target.style.boxShadow = '0 0 0 3px rgba(58,114,194,0.10)';
}
function blurStyle(e: React.FocusEvent<HTMLInputElement>) {
  e.target.style.borderColor = 'var(--border)';
  e.target.style.boxShadow = 'none';
}

function Requirement({ met, label }: { met: boolean; label: string }) {
  return (
    <li className="flex items-center gap-[6px] text-[12px]" style={{ color: met ? 'var(--green)' : 'var(--gray-dk)' }}>
      <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="3" className="flex-shrink-0">
        {met ? <path d="M20 6L9 17l-5-5" /> : <circle cx="12" cy="12" r="9" />}
      </svg>
      {label}
    </li>
  );
}

export default function AccountPage() {
  const auth = useAuth();

  const [current, setCurrent] = useState('');
  const [next, setNext] = useState('');
  const [confirm, setConfirm] = useState('');
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [done, setDone] = useState(false);

  const hasLength = next.length >= MIN_LENGTH;
  const hasLetterNumber = /[A-Za-z]/.test(next) && /[0-9]/.test(next);
  const matches = next.length > 0 && next === confirm;
  const different = next.length > 0 && next !== current;
  const canSubmit = !!current && hasLength && hasLetterNumber && matches && different;

  if (auth.checking) return <AuthLoadingScreen />;
  if (!auth.authenticated) return <AuthLoadingScreen />; // useAuth redirects to /login

  async function handleSubmit(e: FormEvent) {
    e.preventDefault();
    setError('');

    if (!hasLength || !hasLetterNumber) {
      setError(`Password must be at least ${MIN_LENGTH} characters and include a letter and a number.`);
      return;
    }
    if (!matches) {
      setError('The two new passwords don\u2019t match.');
      return;
    }
    if (!different) {
      setError('Your new password must be different from your current one.');
      return;
    }

    setLoading(true);
    try {
      const res = await fetch('/api/auth/change-password', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ currentPassword: current, newPassword: next }),
      });
      const data = await res.json();
      if (!res.ok) {
        setError(data.error || 'Could not change your password. Please try again.');
        return;
      }
      setDone(true);
      setCurrent('');
      setNext('');
      setConfirm('');
    } catch {
      setError('Network error. Please check your connection and try again.');
    } finally {
      setLoading(false);
    }
  }

  return (
    <div className="min-h-screen bg-[var(--bg)]" style={{ fontFamily: 'var(--font-dm-sans, system-ui, sans-serif)' }}>
      <header className="flex items-center justify-between px-5 py-3 border-b border-[var(--border)] bg-white">
        <div className="flex items-center gap-3">
          {/* eslint-disable-next-line @next/next/no-img-element */}
          <img src="/logo.png" alt="EES" className="h-7 w-auto" />
          <div>
            <div className="text-[13px] font-semibold text-[var(--text)]">Account settings</div>
            <div className="text-[10px] text-[var(--gray)]">
              Signed in as {auth.name || auth.username}
            </div>
          </div>
        </div>
        <a
          href="/invoices"
          className="text-[12px] text-[var(--gray-dk)] hover:text-[var(--text)] px-3 py-1 rounded border border-[var(--border)] bg-white"
        >
          Back to portal
        </a>
      </header>

      <div className="flex justify-center px-4 py-10">
        <div className="w-full max-w-[440px]">
          <div className="bg-white rounded-[14px] p-8" style={{ boxShadow: '0 4px 24px rgba(0,0,0,0.06)' }}>
            <h2 className="text-[16px] font-semibold text-[var(--text)] mb-1">Change password</h2>
            <p className="text-[13px] text-[var(--text-md)] mb-6 leading-[1.5]">
              Your username is <span className="font-semibold text-[var(--text)]">{auth.username}</span>.
              Enter your current password and choose a new one.
            </p>

            {done && (
              <div className="flex items-start gap-2 px-3 py-[10px] rounded-[8px] bg-[var(--green-lt)] border border-[var(--green)] text-[var(--green)] text-[13px] mb-5">
                <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" className="flex-shrink-0 mt-[1px]">
                  <path d="M20 6L9 17l-5-5" />
                </svg>
                Your password has been updated.
              </div>
            )}

            <form onSubmit={handleSubmit} className="flex flex-col gap-4">
              <div>
                <label className="block text-[11px] font-semibold uppercase tracking-[.06em] text-[var(--gray)] mb-[5px]">
                  Current password
                </label>
                <input
                  type="password"
                  value={current}
                  onChange={(e) => setCurrent(e.target.value)}
                  required
                  autoComplete="current-password"
                  className={inputClass}
                  style={{ fontFamily: 'inherit' }}
                  onFocus={focusStyle}
                  onBlur={blurStyle}
                />
              </div>

              <div>
                <label className="block text-[11px] font-semibold uppercase tracking-[.06em] text-[var(--gray)] mb-[5px]">
                  New password
                </label>
                <input
                  type="password"
                  value={next}
                  onChange={(e) => setNext(e.target.value)}
                  required
                  autoComplete="new-password"
                  className={inputClass}
                  style={{ fontFamily: 'inherit' }}
                  onFocus={focusStyle}
                  onBlur={blurStyle}
                />
              </div>

              <div>
                <label className="block text-[11px] font-semibold uppercase tracking-[.06em] text-[var(--gray)] mb-[5px]">
                  Confirm new password
                </label>
                <input
                  type="password"
                  value={confirm}
                  onChange={(e) => setConfirm(e.target.value)}
                  required
                  autoComplete="new-password"
                  className={inputClass}
                  style={{ fontFamily: 'inherit' }}
                  onFocus={focusStyle}
                  onBlur={blurStyle}
                />
              </div>

              <ul className="flex flex-col gap-[5px] mt-[2px]">
                <Requirement met={hasLength} label={`At least ${MIN_LENGTH} characters`} />
                <Requirement met={hasLetterNumber} label="Includes a letter and a number" />
                <Requirement met={matches} label="Both new passwords match" />
                <Requirement met={different} label="Different from your current password" />
              </ul>

              {error && (
                <div className="flex items-start gap-2 px-3 py-[9px] rounded-[8px] bg-[var(--red-lt)] border border-[var(--red)] text-[var(--red)] text-[13px]">
                  <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" className="flex-shrink-0 mt-[1px]">
                    <circle cx="12" cy="12" r="10" />
                    <line x1="12" y1="8" x2="12" y2="12" />
                    <line x1="12" y1="16" x2="12.01" y2="16" />
                  </svg>
                  {error}
                </div>
              )}

              <button
                type="submit"
                disabled={loading || !canSubmit}
                className="w-full py-[11px] rounded-[8px] text-[14px] font-semibold text-white transition-all mt-1 disabled:opacity-60 disabled:cursor-not-allowed"
                style={{ background: loading || !canSubmit ? 'var(--gray)' : 'var(--navy)', border: 'none', fontFamily: 'inherit' }}
              >
                {loading ? 'Updating...' : 'Update password'}
              </button>
            </form>
          </div>
        </div>
      </div>
    </div>
  );
}
