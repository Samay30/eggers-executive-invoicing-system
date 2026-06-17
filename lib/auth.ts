// lib/auth.ts
// Secure authentication utilities.
// Uses Node.js built-in crypto — no extra packages needed.
// PBKDF2 with 310,000 iterations for password verification.

import crypto from 'crypto';
import { cookies } from 'next/headers';

// ── Constants ─────────────────────────────────────────────────────────

export const SESSION_COOKIE = 'ees_session';

// User is logged out after 60 minutes of inactivity.
// Even with activity, the session cannot last longer than 12 hours.
export const SESSION_INACTIVITY_MAX_AGE = 10 * 60; // 60 minutes
export const SESSION_ABSOLUTE_MAX_AGE = 60 * 60 * 12; // 12 hours

const PBKDF2_ITERATIONS = 310_000;
const PBKDF2_KEYLEN = 32;
const PBKDF2_DIGEST = 'sha256';

// ── Password hashing ─────────────────────────────────────────────────

export function hashPassword(password: string): string {
  const salt = crypto.randomBytes(16).toString('hex');
  const hash = crypto
    .pbkdf2Sync(password, salt, PBKDF2_ITERATIONS, PBKDF2_KEYLEN, PBKDF2_DIGEST)
    .toString('hex');
  return `${salt}.${hash}`;
}

export function verifyPassword(password: string, stored: string): boolean {
  const [salt, storedHash] = stored.split('.');
  if (!salt || !storedHash) return false;

  const attemptHash = crypto
    .pbkdf2Sync(password, salt, PBKDF2_ITERATIONS, PBKDF2_KEYLEN, PBKDF2_DIGEST)
    .toString('hex');

  try {
    return crypto.timingSafeEqual(
      Buffer.from(attemptHash, 'hex'),
      Buffer.from(storedHash, 'hex')
    );
  } catch {
    return false;
  }
}

// ── Signed session tokens ─────────────────────────────────────────────
// Format: base64url(payload).base64url(signature)

function getJwtSecret(): string {
  const secret = process.env.AUTH_JWT_SECRET;
  if (!secret) throw new Error('AUTH_JWT_SECRET is not configured.');
  return secret;
}

export interface SessionPayload {
  username: string;
  role: 'approver' | 'submitter';
  email: string;
  iat: number;
  exp: number;
  maxExp: number;
}

function signPayload(payloadB64: string): string {
  return crypto
    .createHmac('sha256', getJwtSecret())
    .update(payloadB64)
    .digest('base64url');
}

function encodeSessionPayload(payload: SessionPayload): string {
  const payloadB64 = Buffer.from(JSON.stringify(payload)).toString('base64url');
  const signature = signPayload(payloadB64);
  return `${payloadB64}.${signature}`;
}

export function createSessionToken(username: string, role: 'approver' | 'submitter', email: string): string {
  const now = Math.floor(Date.now() / 1000);
  return encodeSessionPayload({
    username,
    role,
    email,
    iat: now,
    exp: now + SESSION_INACTIVITY_MAX_AGE,
    maxExp: now + SESSION_ABSOLUTE_MAX_AGE,
  });
}

export function refreshSessionToken(session: SessionPayload): string | null {
  const now = Math.floor(Date.now() / 1000);
  if (now > session.maxExp) return null;

  return encodeSessionPayload({
    username: session.username,
    role: session.role,
    email: session.email,
    iat: session.iat,
    exp: Math.min(now + SESSION_INACTIVITY_MAX_AGE, session.maxExp),
    maxExp: session.maxExp,
  });
}

export function verifySessionToken(token: string): SessionPayload | null {
  try {
    const [payloadB64, signature] = token.split('.');
    if (!payloadB64 || !signature) return null;

    const expectedSig = signPayload(payloadB64);
    const sigValid = crypto.timingSafeEqual(
      Buffer.from(signature),
      Buffer.from(expectedSig)
    );
    if (!sigValid) return null;

    const payload: SessionPayload = JSON.parse(
      Buffer.from(payloadB64, 'base64url').toString('utf8')
    );

    const now = Math.floor(Date.now() / 1000);
    if (!payload.username || !payload.role || !payload.exp || !payload.maxExp) return null;
    if (now > payload.exp) return null;
    if (now > payload.maxExp) return null;

    return payload;
  } catch {
    return null;
  }
}

// ── Session cookie helpers ────────────────────────────────────────────

export function setSessionCookie(token: string): void {
  cookies().set(SESSION_COOKIE, token, {
    httpOnly: true,
    secure: process.env.NODE_ENV === 'production',
    sameSite: 'lax',
    maxAge: SESSION_ABSOLUTE_MAX_AGE,
    path: '/',
  });
}

export function clearSessionCookie(): void {
  cookies().set(SESSION_COOKIE, '', {
    httpOnly: true,
    secure: process.env.NODE_ENV === 'production',
    sameSite: 'lax',
    maxAge: 0,
    path: '/',
    expires: new Date(0),
  });
}

export function getSession(): SessionPayload | null {
  const token = cookies().get(SESSION_COOKIE)?.value;
  if (!token) return null;
  return verifySessionToken(token);
}

// ── Password reset tokens ─────────────────────────────────────────────
// A reset token is bound to (a) the username and (b) a short fingerprint of
// the user's CURRENT password hash. Because the fingerprint changes the
// instant a new password is set, a reset link is effectively single-use:
// once it has been used to change the password, the same link (and any other
// outstanding link issued against the old password) stops verifying.

const RESET_TOKEN_TTL = 60 * 15; // 15 minutes

function getResetSecret(): string {
  const secret = process.env.AUTH_RESET_SECRET;
  if (!secret) throw new Error('AUTH_RESET_SECRET is not configured.');
  return secret;
}

/**
 * A short, non-reversible fingerprint of a stored password hash.
 * Used to bind reset tokens to the password they were issued against.
 */
export function passwordHashFingerprint(storedHash: string): string {
  return crypto.createHash('sha256').update(storedHash).digest('hex').slice(0, 16);
}

export interface ResetTokenData {
  username: string;
  fp: string;
}

export function createResetToken(username: string, currentHash: string): string {
  const now = Math.floor(Date.now() / 1000);
  const payload = JSON.stringify({
    username,
    fp: passwordHashFingerprint(currentHash),
    exp: now + RESET_TOKEN_TTL,
  });
  const payloadB64 = Buffer.from(payload).toString('base64url');

  const signature = crypto
    .createHmac('sha256', getResetSecret())
    .update(payloadB64)
    .digest('base64url');

  return `${payloadB64}.${signature}`;
}

/**
 * Verify a reset token's signature and expiry. Returns the username + the
 * password fingerprint it was issued against (the caller must confirm the
 * fingerprint still matches the user's current hash before honouring it).
 */
export function verifyResetToken(token: string): ResetTokenData | null {
  try {
    const [payloadB64, signature] = token.split('.');
    if (!payloadB64 || !signature) return null;

    const expectedSig = crypto
      .createHmac('sha256', getResetSecret())
      .update(payloadB64)
      .digest('base64url');

    const sigValid = crypto.timingSafeEqual(
      Buffer.from(signature),
      Buffer.from(expectedSig)
    );
    if (!sigValid) return null;

    const payload = JSON.parse(Buffer.from(payloadB64, 'base64url').toString('utf8'));
    if (Math.floor(Date.now() / 1000) > payload.exp) return null;
    if (!payload.username || !payload.fp) return null;

    return { username: String(payload.username), fp: String(payload.fp) };
  } catch {
    return null;
  }
}

// ── Password policy ───────────────────────────────────────────────────

export const PASSWORD_MIN_LENGTH = 10;

/**
 * Validate a candidate password against the portal's policy.
 * Returns null when valid, or a human-readable error message when not.
 */
export function validatePasswordStrength(password: string, username?: string): string | null {
  if (typeof password !== 'string' || password.length < PASSWORD_MIN_LENGTH) {
    return `Password must be at least ${PASSWORD_MIN_LENGTH} characters long.`;
  }
  if (password.length > 200) {
    return 'Password is too long.';
  }
  if (!/[A-Za-z]/.test(password) || !/[0-9]/.test(password)) {
    return 'Password must contain at least one letter and one number.';
  }
  if (username && password.toLowerCase().includes(username.toLowerCase()) && username.length >= 3) {
    return 'Password must not contain your username.';
  }
  const common = ['password', '1234567890', 'qwertyuiop', 'eggers1234', 'changeme123'];
  if (common.includes(password.toLowerCase())) {
    return 'That password is too common. Please choose something less predictable.';
  }
  return null;
}

// ── Rate limiting ────────────────────────────────────────────────────

interface RateLimitEntry {
  count: number;
  windowStart: number;
}

const rateLimitMap = new Map<string, RateLimitEntry>();
const RATE_LIMIT_WINDOW = 60 * 15; // 15 minutes
const RATE_LIMIT_MAX = 5;

export function checkRateLimit(ip: string): boolean {
  const now = Math.floor(Date.now() / 1000);
  const entry = rateLimitMap.get(ip);

  if (!entry || now - entry.windowStart > RATE_LIMIT_WINDOW) {
    rateLimitMap.set(ip, { count: 1, windowStart: now });
    return true;
  }

  if (entry.count >= RATE_LIMIT_MAX) return false;

  entry.count += 1;
  return true;
}

export function clearRateLimit(ip: string): void {
  rateLimitMap.delete(ip);
}
