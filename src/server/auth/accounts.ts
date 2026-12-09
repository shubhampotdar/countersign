/**
 * Accounts (D4): the first administrator on a fresh install, signing in with
 * an email address and password, a person's own profile and password, and
 * password-reset links. There is no open sign-up: after the first
 * administrator, accounts come from invitations or from an operator.
 */
import type { Me, SetupBody, SignInBody, UpdateProfileBody } from '../../shared/api/identity';
import type { AccountRow } from '../db/tables/users';
import { HttpError } from '../errors';
import { type Client, type IdentityCore, isoIn, notInDemo } from './core';
import { colorFor, initialsOf } from './people';
import { hashSecret, newSecret, newUserId } from './secrets';

/** How long a password-reset link works. */
export const RESET_LIFETIME_MS = 24 * 60 * 60 * 1000;

export function meOf(account: AccountRow): Me {
  const { id, name, email, title, team, initials, color, role, createdAt } = account;
  return { id, name, email, title, team, initials, color, role, createdAt };
}

export function me(core: IdentityCore, userId: string): Me {
  const account = core.db.users.account(userId);
  if (!account) throw new HttpError('unauthenticated', 'Sign in to continue.');
  return meOf(account);
}

/** A fresh install has no account yet; the demo never needs one. */
export function setupRequired(core: IdentityCore): boolean {
  return !core.settings.demo && core.db.users.countAccounts() === 0;
}

/** Make an account; `password` null leaves it to a reset link. Returns the new person's id. */
export async function createAccount(
  core: IdentityCore,
  account: { name: string; email: string; role: Me['role']; password: string | null },
): Promise<string> {
  const { db, passwords } = core;
  if (db.users.byEmail(account.email))
    throw new HttpError('conflict', 'There is already an account with this email address.', {
      fields: [{ path: 'email', message: 'already has an account' }],
    });
  const passwordHash = account.password === null ? null : await passwords.hash(account.password);
  const id = newUserId();
  db.users.insertAccount({
    id,
    name: account.name,
    title: '',
    team: '',
    initials: initialsOf(account.name),
    color: colorFor(id),
    email: account.email,
    role: account.role,
    passwordHash,
  });
  return id;
}

/** The first administrator. Refused once any account exists, so it cannot be used twice. */
export async function setup(core: IdentityCore, body: SetupBody, client: Client): Promise<string> {
  notInDemo(core, 'Accounts');
  core.limits.setup.take(client.address);
  if (!setupRequired(core))
    throw new HttpError(
      'conflict',
      'This installation already has an administrator. Sign in instead.',
    );
  return createAccount(core, { ...body, role: 'admin' });
}

/** The person whose email and password these are; 401 otherwise, without saying which was wrong. */
export async function signIn(
  core: IdentityCore,
  body: SignInBody,
  client: Client,
): Promise<string> {
  const { db, passwords, limits } = core;
  if (core.settings.demo)
    throw new HttpError('forbidden', 'The demo has no passwords: choose a person from the menu.');
  limits.signInByAddress.take(client.address);
  limits.signInByAccount.take(body.email);
  const account = db.users.byEmail(body.email);
  const stored = account ? db.users.passwordHash(account.id) : null;
  if (!account || !(await passwords.verify(body.password, stored)) || stored === null)
    throw new HttpError('unauthenticated', 'The email address or the password is not right.');
  limits.signInByAccount.clear(body.email);
  // an office behind one address signs in many times a morning: only failures count against it
  limits.signInByAddress.refund(client.address);
  if (passwords.isOutdated(stored))
    db.users.setPasswordHash(account.id, await passwords.hash(body.password));
  return account.id;
}

export function updateProfile(core: IdentityCore, userId: string, body: UpdateProfileBody): Me {
  notInDemo(core, 'Changes to the sample people');
  const { db } = core;
  const current = db.users.account(userId);
  if (!current) throw new HttpError('unauthenticated', 'Sign in to continue.');
  const name = body.name ?? current.name;
  db.users.setProfile(userId, {
    name,
    title: body.title ?? current.title,
    team: body.team ?? current.team,
    initials: initialsOf(name),
  });
  return me(core, userId);
}

/** Change a password; every other session of the person ends. */
export async function changePassword(
  core: IdentityCore,
  userId: string,
  keepSession: number | null,
  body: { currentPassword: string; newPassword: string },
): Promise<void> {
  notInDemo(core, 'Passwords');
  const { db, passwords, limits } = core;
  limits.password.take(userId);
  if (!(await passwords.verify(body.currentPassword, db.users.passwordHash(userId))))
    throw new HttpError('invalid_request', 'Your current password is not right.', {
      fields: [{ path: 'currentPassword', message: 'is not right' }],
    });
  limits.password.clear(userId);
  db.users.setPasswordHash(userId, await passwords.hash(body.newPassword));
  db.sessions.deleteAllOf(userId, keepSession);
}

/** A one-time link to set a new password, for an operator or administrator to pass on. */
export function createPasswordReset(core: IdentityCore, userId: string, origin: string): string {
  const token = newSecret();
  core.db.passwordResets.insert({
    userId,
    tokenHash: hashSecret(token),
    expiresAt: isoIn(core, RESET_LIFETIME_MS),
  });
  return `${origin}/reset-password#${token}`;
}

/** The reset a token names, if it still works; 404 otherwise. */
function findReset(
  core: IdentityCore,
  token: string,
  client: Client,
): { userId: string; expiresAt: string } {
  core.limits.resetLinks.take(client.address);
  const reset = core.db.passwordResets.byTokenHash(hashSecret(token));
  if (!reset || Date.parse(reset.expiresAt) <= core.now())
    throw new HttpError(
      'not_found',
      'This password-reset link does not work: it was used, or it has expired. Ask for a new one.',
    );
  return reset;
}

export function lookUpPasswordReset(
  core: IdentityCore,
  token: string,
  client: Client,
): { email: string; expiresAt: string } {
  const reset = findReset(core, token, client);
  const account = core.db.users.account(reset.userId);
  return { email: account?.email ?? '', expiresAt: reset.expiresAt };
}

/** Set the new password; every session of the person ends, and every other reset link. */
export async function completePasswordReset(
  core: IdentityCore,
  body: { token: string; password: string },
  client: Client,
): Promise<string> {
  notInDemo(core, 'Passwords');
  const { userId } = findReset(core, body.token, client);
  const hash = await core.passwords.hash(body.password);
  core.db.tx(() => {
    core.db.users.setPasswordHash(userId, hash);
    core.db.sessions.deleteAllOf(userId, null);
    core.db.passwordResets.deleteAllOf(userId);
  });
  return userId;
}

/** Without email (D18 comes later) nobody can be sent a link; an administrator makes one instead. */
export function requestPasswordReset(core: IdentityCore, client: Client): never {
  notInDemo(core, 'Passwords');
  core.limits.resetLinks.take(client.address);
  throw new HttpError(
    'conflict',
    'This server cannot send email, so it cannot send a reset link. Ask an administrator for one.',
  );
}
