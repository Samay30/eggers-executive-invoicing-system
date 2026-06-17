// app/api/auth/change-password/route.ts
// Self-service password change for a signed-in user.
//
// Body: { currentPassword: string, newPassword: string }
//
// Requires a valid session. Verifies the current password, enforces the
// password policy, and persists the new hash to the SharePoint credential
// store. The existing session stays valid (we don't force a re-login).

import { NextRequest, NextResponse } from 'next/server';
import {
  getSession,
  verifyPassword,
  validatePasswordStrength,
  hashPassword,
  checkRateLimit,
} from '@/lib/auth';
import { getUserByUsername } from '@/lib/users';
import { getEffectivePasswordHash, setPasswordHash } from '@/lib/credentials';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

export async function POST(request: NextRequest) {
  const session = getSession();
  if (!session) {
    return NextResponse.json({ error: 'Not authenticated.' }, { status: 401 });
  }

  const ip =
    request.headers.get('x-forwarded-for')?.split(',')[0].trim() ||
    request.headers.get('x-real-ip') ||
    '0.0.0.0';

  if (!checkRateLimit(`change-pw:${session.username}:${ip}`)) {
    return NextResponse.json(
      { error: 'Too many attempts. Please wait 15 minutes and try again.' },
      { status: 429 }
    );
  }

  let currentPassword: string;
  let newPassword: string;
  try {
    const body = await request.json();
    currentPassword = String(body.currentPassword || '');
    newPassword = String(body.newPassword || '');
  } catch {
    return NextResponse.json({ error: 'Invalid request body.' }, { status: 400 });
  }

  const user = getUserByUsername(session.username);
  if (!user) {
    return NextResponse.json({ error: 'Account not found.' }, { status: 404 });
  }

  let currentHash: string | null;
  try {
    currentHash = await getEffectivePasswordHash(user);
  } catch (err) {
    console.error('[auth/change-password] Could not read current credential:', err);
    return NextResponse.json(
      { error: 'Could not reach the credential store. Please try again shortly.' },
      { status: 503 }
    );
  }

  if (!currentHash || !verifyPassword(currentPassword, currentHash)) {
    return NextResponse.json({ error: 'Your current password is incorrect.' }, { status: 400 });
  }

  const policyError = validatePasswordStrength(newPassword, user.username);
  if (policyError) {
    return NextResponse.json({ error: policyError }, { status: 400 });
  }

  if (verifyPassword(newPassword, currentHash)) {
    return NextResponse.json(
      { error: 'Your new password must be different from your current one.' },
      { status: 400 }
    );
  }

  try {
    await setPasswordHash(user.username, hashPassword(newPassword));
  } catch (err) {
    console.error('[auth/change-password] Failed to persist new password:', err);
    return NextResponse.json(
      { error: 'Could not save your new password. Please try again shortly.' },
      { status: 503 }
    );
  }

  return NextResponse.json({ ok: true, message: 'Your password has been updated.' });
}
