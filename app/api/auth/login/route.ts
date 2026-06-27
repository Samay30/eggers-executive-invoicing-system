// app/api/auth/login/route.ts
// Two sign-in paths share this endpoint:
//   GET  -> Entra SSO. Builds a PKCE-protected authorize URL and 302-redirects
//           to Microsoft. The "Sign in with Microsoft" button hits this.
//   POST -> Password. Validates username + password against the stored PBKDF2
//           hash, rate-limited to 5 attempts / 15 min / IP. The form hits this.
// Both mint the SAME session token, so everything downstream is identical.

import { NextRequest, NextResponse } from 'next/server';
import { buildAuthCodeUrl, pkce } from '@/lib/entra';
import {
  verifyPassword,
  createSessionToken,
  setSessionCookie,
  checkRateLimit,
  clearRateLimit,
} from '@/lib/auth';
import { getUserByEmail } from '@/lib/users';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

const TEMP_COOKIE_MAX_AGE = 600; // 10 minutes — only needs to survive the round-trip

function sanitizeFrom(from: string | null): string {
  if (!from || !from.startsWith('/') || from.startsWith('//')) return '/invoices';
  return from;
}

// ── GET: start Entra SSO ──────────────────────────────────────────────
export async function GET(request: NextRequest) {
  const from = sanitizeFrom(request.nextUrl.searchParams.get('from'));

  let authUrl: string;
  let state: string;
  let verifier: string;
  try {
    const codes = await pkce.generatePkceCodes();
    verifier = codes.verifier;
    state = pkce.createNewGuid();
    authUrl = await buildAuthCodeUrl({ state, codeChallenge: codes.challenge });
  } catch (err) {
    console.error('[auth/login] failed to build auth URL:', err);
    return NextResponse.redirect(new URL('/login?error=config', request.url));
  }

  const res = NextResponse.redirect(authUrl);
  const cookieOpts = {
    httpOnly: true,
    secure: process.env.NODE_ENV === 'production',
    sameSite: 'lax' as const, // lax so the cookies survive the redirect back from Microsoft
    path: '/',
    maxAge: TEMP_COOKIE_MAX_AGE,
  };
  res.cookies.set('ees_oauth_state', state, cookieOpts);
  res.cookies.set('ees_oauth_verifier', verifier, cookieOpts);
  res.cookies.set('ees_oauth_from', from, cookieOpts);
  return res;
}

// ── POST: username + password ─────────────────────────────────────────
export async function POST(request: NextRequest) {
  const ip =
    request.headers.get('x-forwarded-for')?.split(',')[0].trim() ||
    request.headers.get('x-real-ip') ||
    '0.0.0.0';

  if (!checkRateLimit(ip)) {
    return NextResponse.json(
      { error: 'Too many login attempts. Please wait 15 minutes and try again.' },
      { status: 429 }
    );
  }

  let username: string;
  let password: string;
  try {
    const body = await request.json();
    username = String(body.username || '').trim().toLowerCase();
    password = String(body.password || '');
  } catch {
    return NextResponse.json({ error: 'Invalid request body.' }, { status: 400 });
  }

  const user = getUserByEmail(username);
  if (!user || !user.passwordHashEnvKey) {
    return NextResponse.json({ error: 'Invalid username or password.' }, { status: 401 });
  }

  const storedHash = process.env[user.passwordHashEnvKey];
  if (!storedHash) {
    console.error(`[auth/login] ${user.passwordHashEnvKey} is not configured`);
    return NextResponse.json({ error: 'Server configuration error.' }, { status: 500 });
  }

  if (!verifyPassword(password, storedHash)) {
    return NextResponse.json({ error: 'Invalid username or password.' }, { status: 401 });
  }

  clearRateLimit(ip);
  const token = createSessionToken(user.username, user.role, user.email);
  setSessionCookie(token);

  return NextResponse.json({ ok: true, role: user.role, username: user.username });
}
