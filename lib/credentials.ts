// lib/credentials.ts
// Resolves the *effective* password hash for a user.
//
// Each user has an initial password hash baked into an environment variable
// (see lib/users.ts → passwordHashEnvKey). When a user resets or changes
// their password through the portal, the new hash is persisted to a JSON
// file on SharePoint (see lib/graph.ts → read/writeAuthCredentials), because
// environment variables can't be rewritten at runtime on Vercel.
//
// Resolution order for any given user:
//   1. Override hash from the SharePoint credential store (if present)
//   2. Env-var hash (the originally provisioned password)
//
// On a transient Graph/network error we deliberately fall back to the env
// hash so the portal stays usable during a SharePoint outage. Writes, by
// contrast, surface their errors to the caller — we never want a password
// change to silently disappear.

import { readAuthCredentials, writeAuthCredentials } from '@/lib/graph';
import type { User } from '@/lib/users';

/**
 * The effective password hash for a user: SharePoint override if one exists,
 * otherwise the env-var hash. Returns null only when neither is available.
 */
export async function getEffectivePasswordHash(user: User): Promise<string | null> {
  const envHash = process.env[user.passwordHashEnvKey] || null;

  try {
    const store = await readAuthCredentials();
    const override = store[user.username.toLowerCase()];
    if (override?.passwordHash) return override.passwordHash;
  } catch (err) {
    // SharePoint unreachable — fall back to the provisioned env password so
    // users who never reset can still sign in.
    console.warn('[credentials] Falling back to env hash (store unavailable):', err);
  }

  return envHash;
}

/**
 * Persist a new password hash for a user to the SharePoint credential store.
 * Throws if the store cannot be written (the caller must surface this).
 */
export async function setPasswordHash(username: string, passwordHash: string): Promise<void> {
  const key = username.toLowerCase();
  const store = await readAuthCredentials();
  store[key] = { passwordHash, updatedAt: new Date().toISOString() };
  await writeAuthCredentials(store);
}
