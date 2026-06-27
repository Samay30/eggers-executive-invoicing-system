// lib/entra.ts
// Microsoft Entra ID (Azure AD) sign-in via OpenID Connect.
// Authorization Code flow + PKCE, handled entirely server-side with MSAL Node.
//
// This module is ONLY the front door (authentication). Once Entra confirms who
// the user is, the existing session layer in lib/auth.ts takes over unchanged —
// so middleware, roles, and every API route that calls getSession() keep working.
//
// Credentials: by default this reuses the existing Graph app registration
// (AZURE_TENANT_ID / AZURE_CLIENT_ID / AZURE_CLIENT_SECRET). To use a dedicated
// sign-in app registration instead, set ENTRA_TENANT_ID / ENTRA_CLIENT_ID /
// ENTRA_CLIENT_SECRET and those take precedence.

import {
  ConfidentialClientApplication,
  CryptoProvider,
  LogLevel,
  ResponseMode,
  PromptValue,
  type Configuration,
  type AuthorizationUrlRequest,
  type AuthorizationCodeRequest,
  type AuthenticationResult,
} from '@azure/msal-node';

// ── Configuration ─────────────────────────────────────────────────────

const TENANT_ID = process.env.ENTRA_TENANT_ID || process.env.AZURE_TENANT_ID || '';
const CLIENT_ID = process.env.ENTRA_CLIENT_ID || process.env.AZURE_CLIENT_ID || '';
const CLIENT_SECRET = process.env.ENTRA_CLIENT_SECRET || process.env.AZURE_CLIENT_SECRET || '';

// Sign-in is locked to this tenant. Defaults to our own tenant.
export const ALLOWED_TENANT_ID =
  process.env.ENTRA_ALLOWED_TENANT_ID || process.env.AZURE_TENANT_ID || TENANT_ID;

// Standard OIDC sign-in scopes. MSAL adds openid/profile/offline_access itself.
export const OIDC_SCOPES = ['openid', 'profile', 'email'];

function appBaseUrl(): string {
  // Prefer a dedicated var, but fall back to the app URL you already set for
  // Loxo deep links so there is nothing new to add if it is already present.
  const url =
    process.env.APP_BASE_URL ||
    process.env.NEXT_PUBLIC_APP_URL ||
    process.env.APP_URL;
  if (!url) throw new Error('APP_BASE_URL (or NEXT_PUBLIC_APP_URL) is not configured.');
  return url.replace(/\/+$/, '');
}

// Must match a "Web" redirect URI registered on the app registration, exactly.
export function redirectUri(): string {
  return `${appBaseUrl()}/api/auth/callback`;
}

// Must match a "post logout redirect URI" registered on the app registration.
export function postLogoutRedirectUri(): string {
  return `${appBaseUrl()}/login`;
}

// ── MSAL client (lazily built singleton) ──────────────────────────────

let cachedClient: ConfidentialClientApplication | null = null;

function getClient(): ConfidentialClientApplication {
  if (cachedClient) return cachedClient;

  if (!TENANT_ID || !CLIENT_ID || !CLIENT_SECRET) {
    throw new Error('Entra sign-in is not configured (tenant id / client id / client secret).');
  }

  const config: Configuration = {
    auth: {
      clientId: CLIENT_ID,
      authority: `https://login.microsoftonline.com/${TENANT_ID}`,
      clientSecret: CLIENT_SECRET,
    },
    system: {
      loggerOptions: {
        loggerCallback() {
          /* silence MSAL's internal logging in production */
        },
        piiLoggingEnabled: false,
        logLevel: LogLevel.Warning,
      },
    },
  };

  cachedClient = new ConfidentialClientApplication(config);
  return cachedClient;
}

// PKCE + GUID helper. Stateless and safe to share.
export const pkce = new CryptoProvider();

// ── Flow helpers ──────────────────────────────────────────────────────

export async function buildAuthCodeUrl(opts: {
  state: string;
  codeChallenge: string;
}): Promise<string> {
  const request: AuthorizationUrlRequest = {
    scopes: OIDC_SCOPES,
    redirectUri: redirectUri(),
    responseMode: ResponseMode.QUERY,
    codeChallenge: opts.codeChallenge,
    codeChallengeMethod: 'S256',
    state: opts.state,
    // Let the user pick which work account to use rather than silently
    // reusing whatever browser session happens to be active.
    prompt: PromptValue.SELECT_ACCOUNT,
  };
  return getClient().getAuthCodeUrl(request);
}

export async function exchangeCode(opts: {
  code: string;
  codeVerifier: string;
}): Promise<AuthenticationResult> {
  const request: AuthorizationCodeRequest = {
    code: opts.code,
    scopes: OIDC_SCOPES,
    redirectUri: redirectUri(),
    codeVerifier: opts.codeVerifier,
  };
  return getClient().acquireTokenByCode(request);
}

// Entra's federated sign-out endpoint. Returns the browser to /login.
export function logoutUrl(): string {
  if (!TENANT_ID) throw new Error('Entra sign-in is not configured.');
  const params = new URLSearchParams({ post_logout_redirect_uri: postLogoutRedirectUri() });
  return `https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/logout?${params.toString()}`;
}

// Pull the user's email/UPN out of an MSAL result, trying the most reliable
// claim first. Returns a lowercased string (or '' if nothing usable).
export function emailFromResult(result: AuthenticationResult): string {
  const claims = (result.idTokenClaims ?? {}) as Record<string, unknown>;
  const candidate =
    result.account?.username ||
    (claims.preferred_username as string | undefined) ||
    (claims.email as string | undefined) ||
    (claims.upn as string | undefined) ||
    '';
  return String(candidate).trim().toLowerCase();
}

export function tenantFromResult(result: AuthenticationResult): string {
  const claims = (result.idTokenClaims ?? {}) as Record<string, unknown>;
  return String(result.account?.tenantId || (claims.tid as string | undefined) || '');
}
