// app/api/onedrive/list/route.ts
// Lists all .xlsx files in the configured OneDrive folder.
// Called by the frontend on load to populate the sidebar.

import { NextResponse } from 'next/server';
import { listInvoiceFiles } from '@/lib/graph';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

export async function GET() {
  try {
    const files = await listInvoiceFiles();
    return NextResponse.json({ files });
  } catch (error) {
    const message = error instanceof Error ? error.message : 'Unknown error';

    // If Azure credentials are not configured, return empty list
    // so the app still works with manual uploads in dev.
    if (message.includes('not configured')) {
      return NextResponse.json({ files: [], warning: message });
    }

    console.error('[onedrive/list]', message);
    return NextResponse.json({ error: message }, { status: 500 });
  }
}
