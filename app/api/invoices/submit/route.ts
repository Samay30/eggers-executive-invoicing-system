// app/api/invoices/submit/route.ts
// Called by Aaron/Jason when they click "Submit for Approval".
// Notification email to Adrian is now sent client-side via EmailJS
// in page.tsx — this route just logs the submission server-side.

import { NextRequest, NextResponse } from 'next/server';
import { getSession } from '@/lib/auth';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

interface Body {
  invoiceId:       string;
  candidateName:   string;
  institutionName: string;
  fileName:        string;
  submittedBy:     string;
}

export async function POST(request: NextRequest) {
  const session = getSession();
  if (!session) {
    return NextResponse.json({ error: 'Not authenticated.' }, { status: 401 });
  }
  if (session.role !== 'submitter') {
    return NextResponse.json({ error: 'Only submitters can submit invoices.' }, { status: 403 });
  }

  let body: Body;
  try {
    body = await request.json();
  } catch {
    return NextResponse.json({ error: 'Invalid request body.' }, { status: 400 });
  }

  console.log('[invoices/submit] submission logged:', {
    invoiceId:   body.invoiceId,
    candidate:   body.candidateName,
    institution: body.institutionName,
    submittedBy: body.submittedBy,
    at:          new Date().toISOString(),
  });

  // Email notification is handled client-side via EmailJS in page.tsx
  return NextResponse.json({ ok: true, notified: true });
}