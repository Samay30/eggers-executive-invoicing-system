'use client';
// app/login/page.tsx

import { useState, FormEvent, Suspense } from 'react';
import { useRouter, useSearchParams } from 'next/navigation';

function LoginContent() {
  const router       = useRouter();
  const searchParams = useSearchParams();
  const from         = searchParams.get('from') || '/invoices';

  const [username,  setUsername]  = useState('');
  const [password,  setPassword]  = useState('');
  const [error,     setError]     = useState('');
  const [loading,   setLoading]   = useState(false);

  async function handleLogin(e: FormEvent) {
    e.preventDefault();
    setError('');
    setLoading(true);

    try {
      const res = await fetch('/api/auth/login', {
        method:  'POST',
        headers: { 'Content-Type': 'application/json' },
        body:    JSON.stringify({ username: username.trim().toLowerCase(), password }),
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

        <div
          className="bg-white rounded-[14px] p-8"
          style={{ boxShadow: '0 4px 24px rgba(0,0,0,0.08)' }}
        >
          <h2 className="text-[16px] font-semibold text-[var(--text)] mb-6">Sign in</h2>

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
                placeholder="e.g. adrianr"
                className="w-full px-3 py-[9px] rounded-[8px] text-[14px] text-[var(--text)] border border-[var(--border)] outline-none transition-all"
                style={{ fontFamily: 'inherit' }}
                onFocus={(e) => {
                  e.target.style.borderColor = 'var(--blue-mid)';
                  e.target.style.boxShadow   = '0 0 0 3px rgba(58,114,194,0.10)';
                }}
                onBlur={(e) => {
                  e.target.style.borderColor = 'var(--border)';
                  e.target.style.boxShadow   = 'none';
                }}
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
                className="w-full px-3 py-[9px] rounded-[8px] text-[14px] text-[var(--text)] border border-[var(--border)] outline-none transition-all"
                style={{ fontFamily: 'inherit' }}
                onFocus={(e) => {
                  e.target.style.borderColor = 'var(--blue-mid)';
                  e.target.style.boxShadow   = '0 0 0 3px rgba(58,114,194,0.10)';
                }}
                onBlur={(e) => {
                  e.target.style.borderColor = 'var(--border)';
                  e.target.style.boxShadow   = 'none';
                }}
              />
            </div>

            {error && (
              <div className="flex items-start gap-2 px-3 py-[9px] rounded-[8px] bg-[var(--red-lt)] border border-[var(--red)] text-[var(--red)] text-[13px]">
                <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" className="flex-shrink-0 mt-[1px]">
                  <circle cx="12" cy="12" r="10"/>
                  <line x1="12" y1="8" x2="12" y2="12"/>
                  <line x1="12" y1="16" x2="12.01" y2="16"/>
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
