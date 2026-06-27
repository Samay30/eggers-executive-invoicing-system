// lib/users.ts
// Authorised-user registry for the EES Invoice System.
//
// Supports BOTH sign-in methods:
//   - Entra SSO: Microsoft proves identity; we map the email to a role here.
//   - Password : classic username + password, verified against the PBKDF2 hash
//                stored in the env var named by passwordHashEnvKey.
//
// Deny-by-default for SSO: only people listed here can sign in.
// A user can sign in with a password only if they have a passwordHashEnvKey.
//
// Roles:
//   approver  -> can approve/reject placements (Adrian)
//   submitter -> can submit placements for approval (recruiters)

export type UserRole = 'approver' | 'submitter';

export interface User {
  username: string;            // canonical identity, kept equal to email
  name: string;
  email: string;
  role: UserRole;
  passwordHashEnvKey?: string; // present => password sign-in allowed for this user
  aliases?: string[];          // extra usernames accepted at the password form
}

export const USERS: User[] = [
  {
    username: 'adrianr@eggersesearch.com',
    name: 'Adrian Ridder',
    email: 'adrianr@eggersesearch.com',
    role: 'approver',
    passwordHashEnvKey: 'AUTH_PASSWORD_HASH',
    aliases: ['adrianr'],
  },
  {
    username: 'aaronr@eggersesearch.com',
    name: 'Aaron Rider',
    email: 'aaronr@eggersesearch.com',
    role: 'submitter',
    passwordHashEnvKey: 'AUTH_AARON_PASSWORD_HASH',
    aliases: ['aaron', 'aaronr'],
  },
  {
    username: 'jasone@eggersesearch.com',
    name: 'Jason Eggers',
    email: 'jasone@eggersesearch.com',
    role: 'submitter',
    passwordHashEnvKey: 'AUTH_JASON_PASSWORD_HASH',
    aliases: ['jasone', 'jason'],
  },
];

function normalize(value: string | undefined | null): string {
  return (value ?? '').trim().toLowerCase();
}

// Tolerant lookup: matches email, canonical username, any alias, or the
// local-part of the email (so "adrianr" finds adrianr@eggersesearch.com).
export function getUserByEmail(input: string): User | undefined {
  const target = normalize(input);
  if (!target) return undefined;
  return USERS.find((u) => {
    if (normalize(u.email) === target) return true;
    if (normalize(u.username) === target) return true;
    if ((u.aliases ?? []).some((a) => normalize(a) === target)) return true;
    if (normalize(u.email.split('@')[0]) === target) return true;
    return false;
  });
}

// Backwards-compatible alias used by /api/auth/me (called with session.username).
export function getUserByUsername(username: string): User | undefined {
  return getUserByEmail(username);
}
