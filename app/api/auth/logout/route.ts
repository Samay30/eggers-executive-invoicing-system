// app/api/auth/logout/route.ts
// Two ways out:
//   POST -> local logout. Clears the session cookie and returns JSON. This is
//           what the inactivity timer in hooks/useAuth.tsx already calls, so it
//           keeps working unchanged. The response includes the federated logout
//           URL in case the caller wants to fully sign out of Microsoft too.
//   GET  -> full federated sign-out. Clears the cookie and bounces the browser
//           to Entra's logout endpoint, which returns to /login. Point your
//           "Sign out" button at GET /api/auth/logout for true SSO sign-out.

import { NextRequest, NextResponse } from 'next/server';
import { SESSION_COOKIE } from '@/lib/auth';
import { logoutUrl } from '@/lib/entra';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

function clearSession(res: NextResponse) {
  res.cookies.set(SESSION_COOKIE, '', {
    httpOnly: true,
    secure: process.env.NODE_ENV === 'production',
    sameSite: 'lax',
    path: '/',
    maxAge: 0,
    expires: new Date(0),
  });
}

function safeLogoutUrl(): string | null {
  try {
    return logoutUrl();
  } catch {
    return null;
  }
}

export async function POST() {
  const res = NextResponse.json(
    { ok: true, logoutUrl: safeLogoutUrl() },
    { headers: { 'Cache-Control': 'no-store, no-cache, must-revalidate', Pragma: 'no-cache' } }
  );
  clearSession(res);
  return res;
}

export async function GET(request: NextRequest) {
  const target = safeLogoutUrl() ?? new URL('/login', request.url).toString();
  const res = NextResponse.redirect(target);
  clearSession(res);
  return res;
}
