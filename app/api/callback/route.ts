// app/api/auth/callback/route.ts
// Entra redirects the browser back here with ?code & ?state. We verify the
// state (CSRF), exchange the code for tokens using the stored PKCE verifier,
// confirm the user is in our tenant and on the allowlist, then mint the SAME
// session token the rest of the app already understands. Everything downstream
// (middleware, roles, getSession()) is unchanged.

import { NextRequest, NextResponse } from 'next/server';
import {
  exchangeCode,
  emailFromResult,
  tenantFromResult,
  ALLOWED_TENANT_ID,
} from '@/lib/entra';
import {
  createSessionToken,
  SESSION_COOKIE,
  SESSION_ABSOLUTE_MAX_AGE,
} from '@/lib/auth';
import { getUserByEmail } from '@/lib/users';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

const TEMP_COOKIES = ['ees_oauth_state', 'ees_oauth_verifier', 'ees_oauth_from'];

function clearTempCookies(res: NextResponse) {
  for (const name of TEMP_COOKIES) {
    res.cookies.set(name, '', { path: '/', maxAge: 0, expires: new Date(0) });
  }
}

function fail(request: NextRequest, code: string): NextResponse {
  const res = NextResponse.redirect(new URL(`/login?error=${encodeURIComponent(code)}`, request.url));
  clearTempCookies(res);
  return res;
}

function safeFrom(from: string | undefined): string {
  if (!from || !from.startsWith('/') || from.startsWith('//')) return '/invoices';
  return from;
}

export async function GET(request: NextRequest) {
  const params = request.nextUrl.searchParams;

  // Microsoft can return an error instead of a code (e.g. user cancelled).
  const oauthError = params.get('error');
  if (oauthError) {
    console.error('[auth/callback] entra error:', oauthError, params.get('error_description'));
    return fail(request, 'auth');
  }

  const code = params.get('code');
  const state = params.get('state');
  const cookieState = request.cookies.get('ees_oauth_state')?.value;
  const verifier = request.cookies.get('ees_oauth_verifier')?.value;
  const from = request.cookies.get('ees_oauth_from')?.value;

  // CSRF + completeness check.
  if (!code || !state || !cookieState || !verifier || state !== cookieState) {
    return fail(request, 'auth');
  }

  let result;
  try {
    result = await exchangeCode({ code, codeVerifier: verifier });
  } catch (err) {
    console.error('[auth/callback] token exchange failed:', err);
    return fail(request, 'auth');
  }

  if (!result) return fail(request, 'auth');

  // Lock sign-in to our own Entra tenant.
  const tenant = tenantFromResult(result);
  if (ALLOWED_TENANT_ID && tenant && tenant !== ALLOWED_TENANT_ID) {
    return fail(request, 'tenant');
  }

  // Map the verified email to a role. Deny-by-default if not on the allowlist.
  const email = emailFromResult(result);
  const user = getUserByEmail(email);
  if (!user) {
    console.warn('[auth/callback] unauthorised sign-in attempt:', email || '(no email)');
    return fail(request, 'unauthorized');
  }

  // Hand off to the existing session layer — same token format as before.
  const token = createSessionToken(user.username, user.role, user.email);

  const res = NextResponse.redirect(new URL(safeFrom(from), request.url));
  res.cookies.set(SESSION_COOKIE, token, {
    httpOnly: true,
    secure: process.env.NODE_ENV === 'production',
    sameSite: 'lax',
    path: '/',
    maxAge: SESSION_ABSOLUTE_MAX_AGE,
  });
  clearTempCookies(res);
  return res;
}
