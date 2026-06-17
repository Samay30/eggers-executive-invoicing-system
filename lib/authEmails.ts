// lib/authEmails.ts
// HTML/text builders for the account-recovery emails, styled to match the
// rest of the EES portal's transactional mail (navy header + button).

function esc(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

const NAVY = '#1E2761';
const TEXT = '#1A1D23';
const GRAY = '#6B6F78';

function shell(bodyHtml: string): string {
  return `
  <div style="background:#F7F8FA;padding:32px 0;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;">
    <div style="max-width:520px;margin:0 auto;background:#ffffff;border-radius:14px;overflow:hidden;box-shadow:0 4px 24px rgba(0,0,0,0.06);">
      <div style="background:${NAVY};padding:20px 28px;">
        <div style="color:#ffffff;font-size:14px;font-weight:700;letter-spacing:.06em;">EGGERS EXECUTIVE SEARCH</div>
        <div style="color:#c7cbe6;font-size:12px;margin-top:2px;">Invoice Review Portal</div>
      </div>
      <div style="padding:28px;color:${TEXT};font-size:14px;line-height:1.55;">
        ${bodyHtml}
      </div>
      <div style="padding:16px 28px;border-top:1px solid #E4E6EA;color:${GRAY};font-size:11px;">
        This is an automated message from the Eggers Executive Search Invoice Review Portal.
        If you weren't expecting it, you can safely ignore this email.
      </div>
    </div>
  </div>`;
}

export function buildPasswordResetEmail(opts: {
  name: string;
  resetUrl: string;
  expiresMinutes: number;
}): { subject: string; html: string; text: string } {
  const subject = 'Reset your Invoice Portal password';
  const html = shell(`
    <p style="margin:0 0 14px;">Hi ${esc(opts.name)},</p>
    <p style="margin:0 0 14px;">
      We received a request to reset the password for your Invoice Review Portal account.
      Click the button below to choose a new password.
    </p>
    <p style="margin:22px 0;text-align:center;">
      <a href="${esc(opts.resetUrl)}"
         style="display:inline-block;background:${NAVY};color:#ffffff;text-decoration:none;
                font-weight:600;font-size:14px;padding:12px 28px;border-radius:8px;">
        Reset password
      </a>
    </p>
    <p style="margin:0 0 14px;color:${GRAY};font-size:12px;">
      This link expires in ${opts.expiresMinutes} minutes and can only be used once.
      If you didn't request a reset, no action is needed — your password stays the same.
    </p>
    <p style="margin:14px 0 0;color:${GRAY};font-size:12px;word-break:break-all;">
      If the button doesn't work, paste this link into your browser:<br>${esc(opts.resetUrl)}
    </p>
  `);
  const text = [
    `Hi ${opts.name},`,
    '',
    'We received a request to reset your Invoice Review Portal password.',
    'Open this link to choose a new password:',
    opts.resetUrl,
    '',
    `This link expires in ${opts.expiresMinutes} minutes and can only be used once.`,
    "If you didn't request a reset, you can ignore this email.",
  ].join('\n');
  return { subject, html, text };
}

export function buildUsernameRecoveryEmail(opts: {
  name: string;
  username: string;
  loginUrl: string;
}): { subject: string; html: string; text: string } {
  const subject = 'Your Invoice Portal username';
  const html = shell(`
    <p style="margin:0 0 14px;">Hi ${esc(opts.name)},</p>
    <p style="margin:0 0 14px;">
      You asked us to remind you of the username for your Invoice Review Portal account. It is:
    </p>
    <p style="margin:18px 0;text-align:center;">
      <span style="display:inline-block;background:#EDF2FA;color:${NAVY};font-weight:700;
                   font-size:16px;padding:10px 22px;border-radius:8px;letter-spacing:.02em;">
        ${esc(opts.username)}
      </span>
    </p>
    <p style="margin:22px 0;text-align:center;">
      <a href="${esc(opts.loginUrl)}"
         style="display:inline-block;background:${NAVY};color:#ffffff;text-decoration:none;
                font-weight:600;font-size:14px;padding:12px 28px;border-radius:8px;">
        Go to sign in
      </a>
    </p>
    <p style="margin:0;color:${GRAY};font-size:12px;">
      If you've also forgotten your password, you can reset it from the sign-in page.
    </p>
  `);
  const text = [
    `Hi ${opts.name},`,
    '',
    'Your Invoice Review Portal username is:',
    `  ${opts.username}`,
    '',
    `Sign in here: ${opts.loginUrl}`,
    "If you've also forgotten your password, you can reset it from the sign-in page.",
  ].join('\n');
  return { subject, html, text };
}
