// middleware.ts
// Blocks protected pages before they render. Decodes role from session.

import { NextRequest, NextResponse } from 'next/server';

const SESSION_COOKIE = 'ees_session';

const PUBLIC_PATHS = [
  '/login',
  '/forgot-password',
  '/reset-password',
  '/api/auth/login',
  '/api/auth/logout',
  '/api/auth/reset-password',
  '/api/auth/verify-reset',
  '/api/auth/recover-username',
  '/api/health',
  '/_next',
  '/favicon.ico',
  '/logo.png',
];

const NO_CACHE_HEADERS = {
  'Cache-Control': 'no-store, no-cache, must-revalidate, proxy-revalidate',
  Pragma: 'no-cache',
  Expires: '0',
};

function base64UrlToString(value: string): string {
  const b64 = value.replace(/-/g, '+').replace(/_/g, '/');
  const padded = b64 + '='.repeat((4 - (b64.length % 4)) % 4);
  return atob(padded);
}

function base64UrlToBytes(value: string): Uint8Array {
  const decoded = base64UrlToString(value);
  return Uint8Array.from(decoded, (char) => char.charCodeAt(0));
}

async function verifyToken(token: string, secret: string): Promise<{ valid: boolean; role?: string; username?: string }> {
  try {
    const parts = token.split('.');
    if (parts.length !== 2) return { valid: false };

    const [payloadB64, signatureB64] = parts;
    const enc = new TextEncoder();

    const key = await crypto.subtle.importKey(
      'raw',
      enc.encode(secret),
      { name: 'HMAC', hash: 'SHA-256' },
      false,
      ['verify']
    );

    const signatureBytes = base64UrlToBytes(signatureB64);
    const signatureBuffer = signatureBytes.buffer.slice(
      signatureBytes.byteOffset,
      signatureBytes.byteOffset + signatureBytes.byteLength
    ) as ArrayBuffer;

    const signatureValid = await crypto.subtle.verify(
      'HMAC',
      key,
      signatureBuffer,
      enc.encode(payloadB64)
    );

    if (!signatureValid) return { valid: false };

    const payload = JSON.parse(base64UrlToString(payloadB64));
    const now = Math.floor(Date.now() / 1000);

    if (!payload.username || !payload.role || !payload.exp || !payload.maxExp) return { valid: false };
    if (now > payload.exp) return { valid: false };
    if (now > payload.maxExp) return { valid: false };

    return { valid: true, role: payload.role, username: payload.username };
  } catch {
    return { valid: false };
  }
}

function redirectToLogin(request: NextRequest) {
  const url = new URL('/login', request.url);
  // Preserve the full path + query so deep links (e.g. /invoices?placement=123)
  // survive the sign-in round-trip.
  url.searchParams.set('from', request.nextUrl.pathname + request.nextUrl.search);

  const res = NextResponse.redirect(url);
  res.cookies.set(SESSION_COOKIE, '', {
    httpOnly: true,
    secure: process.env.NODE_ENV === 'production',
    sameSite: 'lax',
    maxAge: 0,
    path: '/',
    expires: new Date(0),
  });

  Object.entries(NO_CACHE_HEADERS).forEach(([key, value]) => {
    res.headers.set(key, value);
  });

  return res;
}

export async function middleware(request: NextRequest) {
  const { pathname } = request.nextUrl;

  const isPublic = PUBLIC_PATHS.some((publicPath) => pathname.startsWith(publicPath));
  if (isPublic) return NextResponse.next();

  const token = request.cookies.get(SESSION_COOKIE)?.value;
  const secret = process.env.AUTH_JWT_SECRET ?? '';

  if (!token || !secret) {
    return redirectToLogin(request);
  }

  const result = await verifyToken(token, secret);
  if (!result.valid) {
    return redirectToLogin(request);
  }

  const res = NextResponse.next();
  Object.entries(NO_CACHE_HEADERS).forEach(([key, value]) => {
    res.headers.set(key, value);
  });
  // Pass role/username downstream via headers so API routes can use them
  if (result.role) res.headers.set('x-user-role', result.role);
  if (result.username) res.headers.set('x-user-username', result.username);

  return res;
}

export const config = {
  matcher: ['/((?!_next/static|_next/image|favicon.ico).*)'],
};