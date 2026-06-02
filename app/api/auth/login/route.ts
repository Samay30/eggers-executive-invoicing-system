// app/api/auth/login/route.ts
// Validates username + password, sets an HttpOnly session cookie on success.
// Rate-limited to 5 attempts per 15 minutes per IP.

import { NextRequest, NextResponse } from 'next/server';
import {
  verifyPassword,
  createSessionToken,
  setSessionCookie,
  checkRateLimit,
  clearRateLimit,
} from '@/lib/auth';
import { getUserByUsername } from '@/lib/users';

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

  const user = getUserByUsername(username);
  if (!user) {
    return NextResponse.json({ error: 'Invalid username or password.' }, { status: 401 });
  }

  const storedHash = process.env[user.passwordHashEnvKey];
  if (!storedHash) {
    console.error(`[auth/login] ${user.passwordHashEnvKey} is not configured`);
    return NextResponse.json({ error: 'Server configuration error.' }, { status: 500 });
  }

  const valid = verifyPassword(password, storedHash);
  if (!valid) {
    return NextResponse.json({ error: 'Invalid username or password.' }, { status: 401 });
  }

  clearRateLimit(ip);
  const token = createSessionToken(user.username, user.role, user.email);
  setSessionCookie(token);

  return NextResponse.json({ ok: true, role: user.role, username: user.username });
}
