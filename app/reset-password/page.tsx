'use client';
// app/reset-password/page.tsx
// Lands here from the emailed reset link (?token=...). Lets the user set a
// new password (entered twice), then posts token + password to
// /api/auth/verify-reset. The token is single-use and expires after 15 min.

import { useState, FormEvent, Suspense } from 'react';
import { useSearchParams } from 'next/navigation';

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

function ResetContent() {
  const searchParams = useSearchParams();
  const token = searchParams.get('token') || '';

  const [password, setPassword] = useState('');
  const [confirm, setConfirm] = useState('');
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [done, setDone] = useState(false);

  const hasLength = password.length >= MIN_LENGTH;
  const hasLetterNumber = /[A-Za-z]/.test(password) && /[0-9]/.test(password);
  const matches = password.length > 0 && password === confirm;
  const canSubmit = hasLength && hasLetterNumber && matches && !!token;

  async function handleSubmit(e: FormEvent) {
    e.preventDefault();
    setError('');

    if (!token) {
      setError('This reset link is missing its token. Please request a new one.');
      return;
    }
    if (!hasLength || !hasLetterNumber) {
      setError(`Password must be at least ${MIN_LENGTH} characters and include a letter and a number.`);
      return;
    }
    if (!matches) {
      setError('The two passwords don\u2019t match.');
      return;
    }

    setLoading(true);
    try {
      const res = await fetch('/api/auth/verify-reset', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ token, password }),
      });
      const data = await res.json();
      if (!res.ok) {
        setError(data.error || 'Could not reset your password. Please try again.');
        return;
      }
      setDone(true);
    } catch {
      setError('Network error. Please check your connection and try again.');
    } finally {
      setLoading(false);
    }
  }

  return (
    <div
      className="min-h-screen flex items-center justify-center bg-[var(--bg)]"
      style={{ fontFamily: 'var(--font-dm-sans, system-ui, sans-serif)' }}
    >
      <div className="w-full max-w-[400px] mx-4">
        <div className="text-center mb-8">
          <div className="flex justify-center mb-4">
            {/* eslint-disable-next-line @next/next/no-img-element */}
            <img src="/logo.png" alt="Eggers Executive Search" className="h-10 w-auto" />
          </div>
          <h1 className="text-[22px] font-semibold text-[var(--text)] mb-1">Invoice Review Portal</h1>
          <p className="text-[13px] text-[var(--gray)]">Eggers Executive Search</p>
        </div>

        <div className="bg-white rounded-[14px] p-8" style={{ boxShadow: '0 4px 24px rgba(0,0,0,0.08)' }}>
          {done ? (
            <div className="flex flex-col gap-4">
              <h2 className="text-[16px] font-semibold text-[var(--text)]">Password updated</h2>
              <div className="flex items-start gap-2 px-3 py-[10px] rounded-[8px] bg-[var(--green-lt)] border border-[var(--green)] text-[var(--green)] text-[13px]">
                <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" className="flex-shrink-0 mt-[1px]">
                  <path d="M20 6L9 17l-5-5" />
                </svg>
                Your password has been changed. You can now sign in with your new password.
              </div>
              <a
                href="/login"
                className="w-full text-center py-[11px] rounded-[8px] text-[14px] font-semibold text-white"
                style={{ background: 'var(--navy)' }}
              >
                Go to sign in
              </a>
            </div>
          ) : (
            <>
              <h2 className="text-[16px] font-semibold text-[var(--text)] mb-2">Choose a new password</h2>
              <p className="text-[13px] text-[var(--text-md)] mb-6 leading-[1.5]">
                Enter a new password for your account below.
              </p>

              <form onSubmit={handleSubmit} className="flex flex-col gap-4">
                <div>
                  <label className="block text-[11px] font-semibold uppercase tracking-[.06em] text-[var(--gray)] mb-[5px]">
                    New password
                  </label>
                  <input
                    type="password"
                    value={password}
                    onChange={(e) => setPassword(e.target.value)}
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
                  <Requirement met={matches} label="Both passwords match" />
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

              <div className="text-center mt-5">
                <a href="/login" className="text-[12px] font-medium text-[var(--blue-mid)] hover:underline">
                  Back to sign in
                </a>
              </div>
            </>
          )}
        </div>

        <p className="text-center text-[11px] text-[var(--gray)] mt-6">
          Access restricted to authorised personnel only.
        </p>
      </div>
    </div>
  );
}

export default function ResetPasswordPage() {
  return (
    <Suspense>
      <ResetContent />
    </Suspense>
  );
}
