// app/api/banks/route.ts
// Read access to the persistent bank contact directory (HQ / AP /
// hiring-official info kept per institution across placements).
//
// GET /api/banks?name=<institution>  → { record: BankRecord | null }
//   Used when a submitter types/selects an institution name on a new
//   invoice, to prefill HQ, AP contact, and hiring officials from the last
//   time EES worked with that bank — including seeing prior contacts if
//   the current one is stale.
// GET /api/banks                     → { banks: BankRecord[] }
//   Full directory, sorted alphabetically — for an autocomplete list.
//
// Writes to the directory happen automatically on invoice approval
// (see app/api/tracker/append/route.ts) — this route is read-only.

import { NextRequest, NextResponse } from 'next/server';
import { getSession } from '@/lib/auth';
import { findBankRecord, listBankRecords } from '@/lib/bankDirectory';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

export async function GET(request: NextRequest) {
  const session = getSession();
  if (!session) {
    return NextResponse.json({ error: 'Not authenticated.' }, { status: 401 });
  }

  const name = request.nextUrl.searchParams.get('name');

  try {
    if (name && name.trim()) {
      const record = await findBankRecord(name);
      return NextResponse.json({ record });
    }
    const banks = await listBankRecords();
    return NextResponse.json({ banks });
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    if (msg.includes('not configured')) {
      // Same soft-fail convention as /api/loxo/drafts — don't break the UI
      // if OneDrive/Graph creds aren't set up yet.
      return NextResponse.json({ record: null, banks: [], warning: msg });
    }
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}
