// app/api/auth/verify-reset/route.ts
// Step 2 of the forgot-password flow: consume the token and set a new password.
//
// Body: { token: string, password: string }
//
// Validates the token signature + expiry, confirms the token was issued
// against the user's CURRENT password (single-use), enforces the password
// policy, then persists the new hash to the SharePoint credential store.

import { NextRequest, NextResponse } from 'next/server';
import {
  verifyResetToken,
  passwordHashFingerprint,
  validatePasswordStrength,
  hashPassword,
  checkRateLimit,
} from '@/lib/auth';
import { getUserByUsername } from '@/lib/users';
import { getEffectivePasswordHash, setPasswordHash } from '@/lib/credentials';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

const INVALID_TOKEN_MSG =
  'This reset link is invalid or has expired. Please request a new one.';

export async function POST(request: NextRequest) {
  const ip =
    request.headers.get('x-forwarded-for')?.split(',')[0].trim() ||
    request.headers.get('x-real-ip') ||
    '0.0.0.0';

  if (!checkRateLimit(`verify-reset:${ip}`)) {
    return NextResponse.json(
      { error: 'Too many attempts. Please wait 15 minutes and try again.' },
      { status: 429 }
    );
  }

  let token: string;
  let password: string;
  try {
    const body = await request.json();
    token = String(body.token || '');
    password = String(body.password || '');
  } catch {
    return NextResponse.json({ error: 'Invalid request body.' }, { status: 400 });
  }

  const data = verifyResetToken(token);
  if (!data) {
    return NextResponse.json({ error: INVALID_TOKEN_MSG }, { status: 400 });
  }

  const user = getUserByUsername(data.username);
  if (!user) {
    return NextResponse.json({ error: INVALID_TOKEN_MSG }, { status: 400 });
  }

  // Confirm the token was issued against the password that's still current.
  // If the password has since changed, the fingerprint won't match and the
  // (already-used or stale) link is rejected.
  let currentHash: string | null;
  try {
    currentHash = await getEffectivePasswordHash(user);
  } catch (err) {
    console.error('[auth/verify-reset] Could not read current credential:', err);
    return NextResponse.json(
      { error: 'Could not reach the credential store. Please try again shortly.' },
      { status: 503 }
    );
  }
  if (!currentHash || passwordHashFingerprint(currentHash) !== data.fp) {
    return NextResponse.json({ error: INVALID_TOKEN_MSG }, { status: 400 });
  }

  const policyError = validatePasswordStrength(password, user.username);
  if (policyError) {
    return NextResponse.json({ error: policyError }, { status: 400 });
  }

  try {
    await setPasswordHash(user.username, hashPassword(password));
  } catch (err) {
    console.error('[auth/verify-reset] Failed to persist new password:', err);
    return NextResponse.json(
      { error: 'Could not save your new password. Please try again shortly.' },
      { status: 503 }
    );
  }

  return NextResponse.json({
    ok: true,
    message: 'Your password has been updated. You can now sign in.',
  });
}
