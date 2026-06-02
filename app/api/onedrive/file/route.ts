// app/api/onedrive/file/route.ts
// Downloads a file from OneDrive by its file ID and returns it as base64.
// The frontend passes this to XLSX.read() for extraction.

import { NextRequest, NextResponse } from 'next/server';
import { downloadFile } from '@/lib/graph';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

export async function GET(request: NextRequest) {
  const fileId = request.nextUrl.searchParams.get('id');

  if (!fileId) {
    return NextResponse.json({ error: 'Missing file id parameter' }, { status: 400 });
  }

  try {
    const buffer = await downloadFile(fileId);
    const base64 = Buffer.from(buffer).toString('base64');
    return NextResponse.json({ data: base64 });
  } catch (error) {
    const message = error instanceof Error ? error.message : 'Unknown error';
    console.error('[onedrive/file]', message);
    return NextResponse.json({ error: message }, { status: 500 });
  }
}
