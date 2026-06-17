// app/api/auth/reset-password/route.ts
// Step 1 of the forgot-password flow: request a reset link.
//
// Body: { identifier: string }   (username OR email)
//
// Always responds 200 with a generic message — we never reveal whether an
// account exists (no user enumeration). When the identifier does match a
// user, we email a single-use, 15-minute reset link to that user's address.
// Rate-limited to 5 requests per 15 minutes per IP.

import { NextRequest, NextResponse } from 'next/server';
import { createResetToken, checkRateLimit } from '@/lib/auth';
import { getUserByIdentifier } from '@/lib/users';
import { getEffectivePasswordHash } from '@/lib/credentials';
import { sendMail } from '@/lib/mailer';
import { buildPasswordResetEmail } from '@/lib/authEmails';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

const GENERIC = {
  ok: true,
  message: 'If an account matches that username or email, a reset link is on its way.',
};

function resolveBaseUrl(request: NextRequest): string {
  const fromEnv = (process.env.NEXT_PUBLIC_APP_URL || process.env.APP_URL || '').trim();
  if (fromEnv) return fromEnv.replace(/\/$/, '');
  // Fall back to the request origin (proxy-aware).
  const proto = request.headers.get('x-forwarded-proto') || 'https';
  const host = request.headers.get('x-forwarded-host') || request.headers.get('host');
  return host ? `${proto}://${host}` : new URL(request.url).origin;
}

export async function POST(request: NextRequest) {
  const ip =
    request.headers.get('x-forwarded-for')?.split(',')[0].trim() ||
    request.headers.get('x-real-ip') ||
    '0.0.0.0';

  if (!checkRateLimit(`reset:${ip}`)) {
    return NextResponse.json(
      { error: 'Too many requests. Please wait 15 minutes and try again.' },
      { status: 429 }
    );
  }

  let identifier: string;
  try {
    const body = await request.json();
    identifier = String(body.identifier || '').trim();
  } catch {
    return NextResponse.json({ error: 'Invalid request body.' }, { status: 400 });
  }

  if (!identifier) {
    return NextResponse.json({ error: 'Please enter your username or email.' }, { status: 400 });
  }

  const user = getUserByIdentifier(identifier);

  // Always return the same generic response, regardless of whether the user
  // exists. Do the email work only when there's a real match.
  if (user) {
    try {
      const currentHash = await getEffectivePasswordHash(user);
      if (currentHash) {
        const token = createResetToken(user.username, currentHash);
        const resetUrl = `${resolveBaseUrl(request)}/reset-password?token=${encodeURIComponent(token)}`;
        const mail = buildPasswordResetEmail({
          name: user.name,
          resetUrl,
          expiresMinutes: 15,
        });
        await sendMail({
          to: user.email,
          subject: mail.subject,
          html: mail.html,
          text: mail.text,
        });
      }
    } catch (err) {
      // Log server-side but don't leak failure to the caller.
      console.error('[auth/reset-password] Failed to send reset email:', err);
    }
  }

  return NextResponse.json(GENERIC);
}
