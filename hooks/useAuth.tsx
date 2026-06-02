// hooks/useAuth.tsx
// Client-side auth guard for protected pages.

'use client';

import { useEffect, useRef, useState } from 'react';

interface AuthState {
  checking: boolean;
  authenticated: boolean;
  username: string | null;
  name: string | null;
  email: string | null;
  role: 'approver' | 'submitter' | null;
  error: string | null;
}

const INACTIVITY_LIMIT_MS = 60 * 60 * 1000;
const SESSION_REFRESH_THROTTLE_MS = 5 * 60 * 1000;

async function callLogout() {
  try {
    await fetch('/api/auth/logout', { method: 'POST', cache: 'no-store' });
  } catch { /* ignore */ }
}

function redirectToLogin(message?: string) {
  const url = new URL('/login', window.location.origin);
  if (message) url.searchParams.set('expired', '1');
  window.location.replace(url.toString());
}

export function useAuth() {
  const [state, setState] = useState<AuthState>({
    checking: true,
    authenticated: false,
    username: null,
    name: null,
    email: null,
    role: null,
    error: null,
  });

  const cancelledRef = useRef(false);
  const idleTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const lastRefreshRef = useRef(0);

  async function verifySession(showChecking = false) {
    if (showChecking) setState((prev) => ({ ...prev, checking: true }));

    try {
      const res = await fetch('/api/auth/me', {
        method: 'GET',
        cache: 'no-store',
        headers: { 'Cache-Control': 'no-cache' },
      });

      if (cancelledRef.current) return false;

      if (!res.ok) {
        setState({ checking: false, authenticated: false, username: null, name: null, email: null, role: null, error: 'Session expired.' });
        redirectToLogin('expired');
        return false;
      }

      const data = await res.json();
      setState({
        checking: false,
        authenticated: true,
        username: data.username ?? null,
        name: data.name ?? null,
        email: data.email ?? null,
        role: data.role ?? null,
        error: null,
      });
      lastRefreshRef.current = Date.now();
      return true;
    } catch {
      if (cancelledRef.current) return false;
      setState({ checking: false, authenticated: false, username: null, name: null, email: null, role: null, error: 'Could not verify session.' });
      redirectToLogin('expired');
      return false;
    }
  }

  function resetIdleTimer() {
    if (idleTimerRef.current) clearTimeout(idleTimerRef.current);
    idleTimerRef.current = setTimeout(async () => {
      await callLogout();
      redirectToLogin('expired');
    }, INACTIVITY_LIMIT_MS);
  }

  function handleActivity() {
    resetIdleTimer();
    const now = Date.now();
    if (now - lastRefreshRef.current > SESSION_REFRESH_THROTTLE_MS) {
      verifySession();
    }
  }

  useEffect(() => {
    cancelledRef.current = false;
    verifySession(true);

    const events = ['mousedown', 'keydown', 'touchstart', 'scroll'];
    events.forEach((ev) => window.addEventListener(ev, handleActivity, { passive: true }));
    resetIdleTimer();

    return () => {
      cancelledRef.current = true;
      if (idleTimerRef.current) clearTimeout(idleTimerRef.current);
      events.forEach((ev) => window.removeEventListener(ev, handleActivity));
    };
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  return state;
}

export function AuthLoadingScreen() {
  return (
    <div className="min-h-screen flex items-center justify-center bg-[var(--bg)]">
      <div className="text-[13px] text-[var(--gray)]">Loading…</div>
    </div>
  );
}
