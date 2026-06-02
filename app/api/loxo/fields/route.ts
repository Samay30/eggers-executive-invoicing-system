// app/api/loxo/fields/route.ts
// GET /api/loxo/fields — call once to discover your custom field slugs
// Then update SLUG_* constants in lib/loxoMapper.ts

import { NextResponse } from 'next/server';
import { listDynamicFields } from '@/lib/loxo';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

export async function GET() {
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