// app/api/loxo/fields/route.ts
// Utility endpoint — call this ONCE after setup to discover your Loxo
// custom field slugs. The response tells you what to put in loxoMapper.ts.
//
// GET /api/loxo/fields    (requires auth)
//
// Example response:
// [
//   { "slug": "contract_type",   "name": "Contract Type",    "type": "select" },
//   { "slug": "fee_percentage",  "name": "Fee Percentage",   "type": "number" },
//   ...
// ]
//
// Take the slug values and update the SLUG_* constants at the top of
// lib/loxoMapper.ts to match.

import { NextRequest, NextResponse } from 'next/server';
import { getSession } from '@/lib/auth';
import { listDynamicFields } from '@/lib/loxo';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

export async function GET(_request: NextRequest) {
  const session = getSession();
  if (!session) return NextResponse.json({ error: 'Not authenticated' }, { status: 401 });

  try {
    const fields = await listDynamicFields();
    return NextResponse.json({
      count: fields.length,
      fields,
      hint: 'Update the SLUG_* constants in lib/loxoMapper.ts with the slug values above.',
    });
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}
