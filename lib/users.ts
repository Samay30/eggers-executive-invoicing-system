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
    email: 'aaron@eggersexecutivesearch.com',
    role: 'submitter',
    passwordHashEnvKey: 'AUTH_AARON_PASSWORD_HASH',
  },
  {
    username: 'jasone@eggersesearch.com',
    name: 'Jason Eggers',
    email: 'jason@eggersexecutivesearch.com',
    role: 'submitter',
    passwordHashEnvKey: 'AUTH_JASON_PASSWORD_HASH',
  },
];

export function getUserByUsername(username: string): User | undefined {
  return USERS.find((u) => u.username.toLowerCase() === username.toLowerCase());
}
