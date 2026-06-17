// app/api/health/route.ts
// Simple health check endpoint. Returns environment variable status
// (without exposing values) so you can verify config on deploy.

import { NextResponse } from 'next/server';

export const runtime = 'nodejs';

export async function GET() {
  const checks = {
    // Auth
    auth_jwt_secret:          !!process.env.AUTH_JWT_SECRET,
    auth_reset_secret:        !!process.env.AUTH_RESET_SECRET,
    auth_password_hash:       !!process.env.AUTH_PASSWORD_HASH,
    auth_aaron_hash:          !!process.env.AUTH_AARON_PASSWORD_HASH,
    auth_jason_hash:          !!process.env.AUTH_JASON_PASSWORD_HASH,

    // OneDrive
    azure_tenant_id:          !!process.env.AZURE_TENANT_ID,
    azure_client_id:          !!process.env.AZURE_CLIENT_ID,
    azure_client_secret:      !!process.env.AZURE_CLIENT_SECRET,
    onedrive_site_id:         !!process.env.ONEDRIVE_SITE_ID,
    onedrive_drive_id:        !!process.env.ONEDRIVE_DRIVE_ID,

    // SMTP
    smtp_host:                !!process.env.SMTP_HOST,
    smtp_user:                !!process.env.SMTP_USER,
    smtp_password:            !!process.env.SMTP_PASSWORD,

    // Tracker
    tracker_drive_id:         !!process.env.TRACKER_DRIVE_ID,
    tracker_file_id:          !!process.env.TRACKER_FILE_ID,
  };

  const allGood = Object.values(checks).every(Boolean);

  return NextResponse.json(
    {
      status: allGood ? 'ok' : 'partial',
      checks,
      timestamp: new Date().toISOString(),
    },
    { status: 200 }
  );
}
