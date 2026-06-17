'use client';
// app/forgot-password/page.tsx
// Account-recovery entry point. Two modes:
//   • "password" — enter username/email → emailed a reset link
//   • "username" — enter email          → emailed your username
// Both endpoints return a generic success message (no account enumeration),
// so the UI always shows the same confirmation once submitted.

import { useState, FormEvent } from 'react';

type Mode = 'password' | 'username';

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

export default function ForgotPasswordPage() {
  const [mode, setMode] = useState<Mode>('password');
  const [value, setValue] = useState('');
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [done, setDone] = useState<string | null>(null);

  function switchMode(next: Mode) {
    setMode(next);
    setValue('');
    setError('');
    setDone(null);
  }

  async function handleSubmit(e: FormEvent) {
    e.preventDefault();
    setError('');
    setLoading(true);

    try {
      const endpoint =
        mode === 'password' ? '/api/auth/reset-password' : '/api/auth/recover-username';
      const payload =
        mode === 'password'
          ? { identifier: value.trim() }
          : { email: value.trim().toLowerCase() };

      const res = await fetch(endpoint, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload),
      });
      const data = await res.json();

      if (!res.ok) {
        setError(data.error || 'Something went wrong. Please try again.');
        return;
      }
      setDone(data.message || 'Request received. Please check your email.');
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
              <div className="flex items-start gap-2 px-3 py-[10px] rounded-[8px] bg-[var(--green-lt)] border border-[var(--green)] text-[var(--green)] text-[13px]">
                <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" className="flex-shrink-0 mt-[1px]">
                  <path d="M20 6L9 17l-5-5" />
                </svg>
                {done}
              </div>
              <a
                href="/login"
                className="w-full text-center py-[11px] rounded-[8px] text-[14px] font-semibold text-white"
                style={{ background: 'var(--navy)' }}
              >
                Back to sign in
              </a>
            </div>
          ) : (
            <>
              {/* Mode toggle */}
              <div className="flex rounded-[8px] border border-[var(--border)] p-[3px] mb-6 bg-[var(--bg)]">
                <button
                  type="button"
                  onClick={() => switchMode('password')}
                  className="flex-1 py-[7px] rounded-[6px] text-[12px] font-semibold transition-all"
                  style={
                    mode === 'password'
                      ? { background: 'white', color: 'var(--text)', boxShadow: '0 1px 2px rgba(0,0,0,0.06)' }
                      : { background: 'transparent', color: 'var(--gray-dk)' }
                  }
                >
                  Reset password
                </button>
                <button
                  type="button"
                  onClick={() => switchMode('username')}
                  className="flex-1 py-[7px] rounded-[6px] text-[12px] font-semibold transition-all"
                  style={
                    mode === 'username'
                      ? { background: 'white', color: 'var(--text)', boxShadow: '0 1px 2px rgba(0,0,0,0.06)' }
                      : { background: 'transparent', color: 'var(--gray-dk)' }
                  }
                >
                  Recover username
                </button>
              </div>

              <p className="text-[13px] text-[var(--text-md)] mb-5 leading-[1.5]">
                {mode === 'password'
                  ? 'Enter your username or email and we\u2019ll send you a link to reset your password.'
                  : 'Enter your email and we\u2019ll send you the username for your account.'}
              </p>

              <form onSubmit={handleSubmit} className="flex flex-col gap-4">
                <div>
                  <label className="block text-[11px] font-semibold uppercase tracking-[.06em] text-[var(--gray)] mb-[5px]">
                    {mode === 'password' ? 'Username or email' : 'Email'}
                  </label>
                  <input
                    type={mode === 'password' ? 'text' : 'email'}
                    value={value}
                    onChange={(e) => setValue(e.target.value)}
                    required
                    autoComplete={mode === 'password' ? 'username' : 'email'}
                    placeholder={mode === 'password' ? 'e.g. adrianr' : 'you@eggersesearch.com'}
                    className={inputClass}
                    style={{ fontFamily: 'inherit' }}
                    onFocus={focusStyle}
                    onBlur={blurStyle}
                  />
                </div>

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
                  disabled={loading}
                  className="w-full py-[11px] rounded-[8px] text-[14px] font-semibold text-white transition-all mt-1 disabled:opacity-60 disabled:cursor-not-allowed"
                  style={{ background: loading ? 'var(--gray)' : 'var(--navy)', border: 'none', fontFamily: 'inherit' }}
                >
                  {loading
                    ? 'Sending...'
                    : mode === 'password'
                    ? 'Send reset link'
                    : 'Send username'}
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
