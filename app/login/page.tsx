'use client';
// app/login/page.tsx
// Two ways in: "Sign in with Microsoft" (Entra SSO) and the username/password form.

import { useState, FormEvent, Suspense } from 'react';
import { useSearchParams } from 'next/navigation';

const ERROR_MESSAGES: Record<string, string> = {
  unauthorized: 'This account is not authorised to use the portal. Please contact your administrator.',
  tenant: 'Please sign in with your Eggers Executive Search account.',
  auth: 'Sign-in could not be completed. Please try again.',
  config: 'Sign-in is temporarily unavailable. Please contact your administrator.',
};

const inputClass =
  'w-full px-3 py-[9px] rounded-[8px] text-[14px] text-[var(--text)] border border-[var(--border)] outline-none transition-all';

function focusOn(e: React.FocusEvent<HTMLInputElement>) {
  e.target.style.borderColor = 'var(--blue-mid)';
  e.target.style.boxShadow = '0 0 0 3px rgba(58,114,194,0.10)';
}
function focusOff(e: React.FocusEvent<HTMLInputElement>) {
  e.target.style.borderColor = 'var(--border)';
  e.target.style.boxShadow = 'none';
}

function LoginContent() {
  const searchParams = useSearchParams();
  const from = searchParams.get('from') || '/invoices';
  const errorCode = searchParams.get('error');
  const expired = searchParams.get('expired');

  const ssoMessage = errorCode
    ? ERROR_MESSAGES[errorCode] || 'Sign-in failed. Please try again.'
    : expired
    ? 'Your session has expired. Please sign in again.'
    : '';

  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [error, setError] = useState('');
  const [loading, setLoading] = useState(false);

  const signInHref = `/api/auth/login?from=${encodeURIComponent(from)}`;

  async function handleLogin(e: FormEvent) {
    e.preventDefault();
    setError('');
    setLoading(true);
    try {
      const res = await fetch('/api/auth/login', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ username: username.trim().toLowerCase(), password }),
      });
      const data = await res.json();
      if (!res.ok) {
        setError(data.error || 'Login failed. Please try again.');
        return;
      }
      window.location.href = from;
    } catch {
      setError('Network error. Please check your connection and try again.');
    } finally {
      setLoading(false);
    }
  }

  const message = error || ssoMessage;

  return (
    <div
      className="min-h-screen flex items-center justify-center bg-[var(--bg)]"
      style={{ fontFamily: 'var(--font-dm-sans, system-ui, sans-serif)' }}
    >
      <div className="w-full max-w-[400px] mx-4">
        {/* Logo + title */}
        <div className="text-center mb-8">
          <div className="flex justify-center mb-4">
            {/* eslint-disable-next-line @next/next/no-img-element */}
            <img src="/logo.png" alt="Eggers Executive Search" className="h-10 w-auto" />
          </div>
          <h1 className="text-[22px] font-semibold text-[var(--text)] mb-1">
            Invoice Review Portal
          </h1>
          <p className="text-[13px] text-[var(--gray)]">Eggers Executive Search</p>
        </div>

        <div className="bg-white rounded-[14px] p-8" style={{ boxShadow: '0 4px 24px rgba(0,0,0,0.08)' }}>
          <h2 className="text-[16px] font-semibold text-[var(--text)] mb-6">Sign in</h2>

          {message && (
            <div className="flex items-start gap-2 px-3 py-[9px] rounded-[8px] bg-[var(--red-lt)] border border-[var(--red)] text-[var(--red)] text-[13px] mb-4">
              <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" className="flex-shrink-0 mt-[1px]">
                <circle cx="12" cy="12" r="10" />
                <line x1="12" y1="8" x2="12" y2="12" />
                <line x1="12" y1="16" x2="12.01" y2="16" />
              </svg>
              {message}
            </div>
          )}

          {/* Entra SSO */}
          <a
            href={signInHref}
            className="w-full flex items-center justify-center gap-[10px] py-[11px] rounded-[8px] text-[14px] font-semibold text-white transition-all no-underline"
            style={{ background: 'var(--navy)', border: 'none', fontFamily: 'inherit' }}
          >
            <svg width="18" height="18" viewBox="0 0 21 21" aria-hidden="true">
              <rect x="1" y="1" width="9" height="9" fill="#F25022" />
              <rect x="11" y="1" width="9" height="9" fill="#7FBA00" />
              <rect x="1" y="11" width="9" height="9" fill="#00A4EF" />
              <rect x="11" y="11" width="9" height="9" fill="#FFB900" />
            </svg>
            Sign in with Microsoft
          </a>

          {/* Divider */}
          <div className="flex items-center gap-3 my-5">
            <div className="flex-1 h-px bg-[var(--border)]" />
            <span className="text-[11px] uppercase tracking-[.06em] text-[var(--gray)]">or</span>
            <div className="flex-1 h-px bg-[var(--border)]" />
          </div>

          {/* Password */}
          <form onSubmit={handleLogin} className="flex flex-col gap-4">
            <div>
              <label className="block text-[11px] font-semibold uppercase tracking-[.06em] text-[var(--gray)] mb-[5px]">
                Username
              </label>
              <input
                type="text"
                value={username}
                onChange={(e) => setUsername(e.target.value)}
                required
                autoComplete="username"
                placeholder="you@eggersesearch.com"
                className={inputClass}
                style={{ fontFamily: 'inherit' }}
                onFocus={focusOn}
                onBlur={focusOff}
              />
            </div>

            <div>
              <label className="block text-[11px] font-semibold uppercase tracking-[.06em] text-[var(--gray)] mb-[5px]">
                Password
              </label>
              <input
                type="password"
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                required
                autoComplete="current-password"
                className={inputClass}
                style={{ fontFamily: 'inherit' }}
                onFocus={focusOn}
                onBlur={focusOff}
              />
            </div>

            <button
              type="submit"
              disabled={loading}
              className="w-full py-[11px] rounded-[8px] text-[14px] font-semibold text-white transition-all mt-1 disabled:opacity-60 disabled:cursor-not-allowed"
              style={{ background: loading ? 'var(--gray)' : 'var(--navy)', border: 'none', fontFamily: 'inherit' }}
            >
              {loading ? 'Signing in...' : 'Sign in'}
            </button>
          </form>
        </div>

        <p className="text-center text-[11px] text-[var(--gray)] mt-6">
          Access restricted to authorised personnel only.
        </p>
      </div>
    </div>
  );
}

export default function LoginPage() {
  return (
    <Suspense>
      <LoginContent />
    </Suspense>
  );
}
