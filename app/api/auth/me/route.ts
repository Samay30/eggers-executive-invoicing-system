// app/api/auth/me/route.ts
// Returns the current user's session data. Used by the client auth hook.

import { NextRequest, NextResponse } from 'next/server';
import { getSession, refreshSessionToken, setSessionCookie } from '@/lib/auth';
import { getUserByUsername } from '@/lib/users';

export async function GET(request: NextRequest) {
  void request;
  const session = getSession();
  if (!session) {
    return NextResponse.json({ error: 'Not authenticated.' }, { status: 401 });
  }

  // Refresh the inactivity timer
  const refreshed = refreshSessionToken(session);
  if (!refreshed) {
    return NextResponse.json({ error: 'Session expired.' }, { status: 401 });
  }
  setSessionCookie(refreshed);

  const user = getUserByUsername(session.username);

  return NextResponse.json({
    username: session.username,
    role: session.role,
    email: session.email,
    name: user?.name ?? session.username,
  });
}
