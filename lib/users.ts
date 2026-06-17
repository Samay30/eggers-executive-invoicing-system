// lib/users.ts
// User registry for the EES Invoice System.
// Three users: Adrian (approver), Aaron and Jason (submitters).

export type UserRole = 'approver' | 'submitter';

export interface User {
  username: string;
  name: string;
  email: string;
  role: UserRole;
  passwordHashEnvKey: string; // env var key holding the salt.hash
}

export const USERS: User[] = [
  {
    username: 'adrianr',
    name: 'Adrian Ridder',
    email: 'adrianr@eggersesearch.com',
    role: 'approver',
    passwordHashEnvKey: 'AUTH_PASSWORD_HASH', // existing hash preserved
  },
  {
    username: 'aaron',
    name: 'Aaron Rider',
    email: 'aaronr@eggersesearch.com',
    role: 'submitter',
    passwordHashEnvKey: 'AUTH_AARON_PASSWORD_HASH',
  },
  {
    username: 'jasone@eggersesearch.com',
    name: 'Jason Eggers',
    email: 'jasone@eggersesearch.com',
    role: 'submitter',
    passwordHashEnvKey: 'AUTH_JASON_PASSWORD_HASH',
  },
];

export function getUserByUsername(username: string): User | undefined {
  return USERS.find((u) => u.username.toLowerCase() === username.toLowerCase());
}

export function getUserByEmail(email: string): User | undefined {
  return USERS.find((u) => u.email.toLowerCase() === email.toLowerCase());
}

/**
 * Look a user up by either their username or their email address.
 * Used by the "forgot password" flow, where the person may type either.
 */
export function getUserByIdentifier(identifier: string): User | undefined {
  const id = identifier.trim().toLowerCase();
  return getUserByUsername(id) || getUserByEmail(id);
}