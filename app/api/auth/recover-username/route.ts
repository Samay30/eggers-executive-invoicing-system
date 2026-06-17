// app/api/auth/recover-username/route.ts
// Forgot-username flow: email the account's username to its owner.
//
// Body: { email: string }
//
// Always responds 200 with a generic message (no account enumeration).
// When the email matches a user, we send that user their username.
// Rate-limited to 5 requests per 15 minutes per IP.

import { NextRequest, NextResponse } from 'next/server';
import { checkRateLimit } from '@/lib/auth';
import { getUserByEmail } from '@/lib/users';
import { sendMail } from '@/lib/mailer';
import { buildUsernameRecoveryEmail } from '@/lib/authEmails';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

const GENERIC = {
  ok: true,
  message: 'If that email matches an account, we\'ve sent the username to it.',
};

function resolveBaseUrl(request: NextRequest): string {
  const fromEnv = (process.env.NEXT_PUBLIC_APP_URL || process.env.APP_URL || '').trim();
  if (fromEnv) return fromEnv.replace(/\/$/, '');
  const proto = request.headers.get('x-forwarded-proto') || 'https';
  const host = request.headers.get('x-forwarded-host') || request.headers.get('host');
  return host ? `${proto}://${host}` : new URL(request.url).origin;
}

export async function POST(request: NextRequest) {
  const ip =
    request.headers.get('x-forwarded-for')?.split(',')[0].trim() ||
    request.headers.get('x-real-ip') ||
    '0.0.0.0';

  if (!checkRateLimit(`recover-username:${ip}`)) {
    return NextResponse.json(
      { error: 'Too many requests. Please wait 15 minutes and try again.' },
      { status: 429 }
    );
  }

  let email: string;
  try {
    const body = await request.json();
    email = String(body.email || '').trim();
  } catch {
    return NextResponse.json({ error: 'Invalid request body.' }, { status: 400 });
  }

  if (!email) {
    return NextResponse.json({ error: 'Please enter your email address.' }, { status: 400 });
  }

  const user = getUserByEmail(email);
  if (user) {
    try {
      const mail = buildUsernameRecoveryEmail({
        name: user.name,
        username: user.username,
        loginUrl: `${resolveBaseUrl(request)}/login`,
      });
      await sendMail({
        to: user.email,
        subject: mail.subject,
        html: mail.html,
        text: mail.text,
      });
    } catch (err) {
      console.error('[auth/recover-username] Failed to send username email:', err);
    }
  }

  return NextResponse.json(GENERIC);
}
