// app/api/email/send/route.ts
// Server-side SMTP email send (replaces client-side EmailJS).
// Used for both the submission notification (submitter → Adrian) and the
// approved invoice email (approver → Aaron/Jason/recruiters).
//
// Auth-gated: any logged-in user may send. The email content (subject,
// HTML) is built by the caller exactly as before — this route only
// transports it over SMTP.

import { NextRequest, NextResponse } from 'next/server';
import { getSession } from '@/lib/auth';
import { sendMail } from '@/lib/mailer';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

interface Body {
  to:       string;
  cc?:      string[];
  subject:  string;
  html:     string;
  replyTo?: string;
}

export async function POST(request: NextRequest) {
  const session = getSession();
  if (!session) {
    return NextResponse.json({ error: 'Not authenticated.' }, { status: 401 });
  }

  let body: Body;
  try {
    body = await request.json();
  } catch {
    return NextResponse.json({ error: 'Invalid request body.' }, { status: 400 });
  }

  if (!body.to || !body.subject || !body.html) {
    return NextResponse.json({ error: 'Missing to, subject, or html.' }, { status: 400 });
  }

  try {
    const result = await sendMail({
      to:      body.to,
      cc:      body.cc || [],
      subject: body.subject,
      html:    body.html,
      replyTo: body.replyTo,
    });
    if (result.redirectedTo) {
      console.log(`[email/send] TEST MODE — redirected to ${result.redirectedTo} (original: ${body.to}${body.cc?.length ? ', cc: ' + body.cc.join(', ') : ''})`);
    }
    return NextResponse.json({ ok: true, messageId: result.messageId, testRedirect: result.redirectedTo || null });
  } catch (err: any) {
    console.error('[email/send] failed:', err?.message || err);
    return NextResponse.json({ error: err?.message || 'Email send failed.' }, { status: 500 });
  }
}