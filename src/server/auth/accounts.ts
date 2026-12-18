/**
 * Accounts (D4): the first administrator on a fresh install, signing in with
 * an email address and password, a person's own profile and password, and
 * password-reset links. There is no open sign-up: after the first
 * administrator, accounts come from invitations or from an operator.
 */
import type { Me, SetupBody, SignInBody, UpdateProfileBody } from '../../shared/api/identity';
import { passwordResetLink } from '../../shared/api/links';
import type { AccountRow } from '../db/tables/users';
import { HttpError } from '../errors';
import { accountTarget, audit } from './audit';
import { type Client, type IdentityCore, isoIn, notInDemo } from './core';
import { colorFor, initialsOf } from './people';
import { addressKey } from './rate-limit';
import { queueEmail } from '../mail/outbox';
import { settle } from '../work/request-context';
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

/**
 * A fresh install has no administrator yet; the demo never needs one. One
 * made by `countersign user create --admin` counts before their password is set.
 */
export function setupRequired(core: IdentityCore): boolean {
  return !core.settings.demo && core.db.users.countAdmins() === 0;
}

interface NewAccount {
  name: string;
  email: string;
  role: Me['role'];
}

function addressTaken(): HttpError {
  return new HttpError('conflict', 'There is already an account with this email address.', {
    fields: [{ path: 'email', message: 'already has an account' }],
    reason: 'already_exists',
  });
}

/**
 * Store an account whose password is already hashed. Call it inside the
 * transaction that makes the account, which checks the address again there.
 */
export function insertAccount(
  core: IdentityCore,
  account: NewAccount,
  passwordHash: string | null,
  /** the account whose invitation makes this one, for its share of the engine (responsible.ts) */
  invitedBy: string | null = null,
): string {
  const { db } = core;
  if (db.users.byEmail(account.email)) throw addressTaken();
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
    invitedBy,
  });
  return id;
}

/**
 * Make an account; `password` null leaves it to a reset link. The password is
 * hashed first, then the address is checked again as the account is stored.
 * Returns the new person's id.
 */
export async function createAccount(
  core: IdentityCore,
  account: NewAccount & { password: string | null },
): Promise<string> {
  const { db, passwords } = core;
  // said early, before the slow hash; checked again below
  if (db.users.byEmail(account.email)) throw addressTaken();
  const passwordHash = account.password === null ? null : await passwords.hash(account.password);
  return db.immediate(() => insertAccount(core, account, passwordHash));
}

function alreadySetUp(): HttpError {
  return new HttpError(
    'conflict',
    'This installation already has an administrator. Sign in instead.',
  );
}

/**
 * The first administrator. Refused once an administrator exists, checked
 * again after the password is hashed, in the transaction that stores the
 * account, so two people setting up at once make one administrator.
 */
export async function setup(core: IdentityCore, body: SetupBody, client: Client): Promise<string> {
  notInDemo(core, 'Accounts');
  core.limits.setup.take(addressKey(client.address));
  if (!setupRequired(core)) throw alreadySetUp();
  const passwordHash = await core.passwords.hash(body.password);
  return core.db.immediate(() => {
    if (!setupRequired(core)) throw alreadySetUp();
    const id = insertAccount(
      core,
      { name: body.name, email: body.email, role: 'admin' },
      passwordHash,
    );
    audit(core.db, id, client, { action: 'setup', target: accountTarget(core.db, id) });
    // the session and the answer go with it (identity.ts)
    settle(id);
    return id;
  });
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
  const address = addressKey(client.address);
  const accountFromAddress = `${body.email} ${address}`;
  limits.signInByAddress.take(address);
  limits.signInByAccountAndAddress.take(accountFromAddress);
  limits.signInByAccount.take(body.email);
  const account = db.users.byEmail(body.email);
  const stored = account ? db.users.passwordHash(account.id) : null;
  // always derive a key, against a decoy when there is no password, so how long the answer
  // takes says nothing about whether the address has an account
  const matches = await passwords.verify(body.password, stored);
  if (!account || stored === null || !matches) {
    audit(db, null, client, {
      action: 'sign-in-failed',
      target: account ? accountTarget(db, account.id) : null,
      detail: { email: body.email },
    });
    throw new HttpError('unauthenticated', 'The email address or the password is not right.');
  }
  limits.signInByAccountAndAddress.clear(accountFromAddress);
  // an office behind one address signs in many times a morning: only failures count against it
  limits.signInByAccount.refund(body.email);
  limits.signInByAddress.refund(address);
  const rehashed = passwords.isOutdated(stored) ? await passwords.hash(body.password) : null;
  // one write: the sign-in on the record, the session and its answer (identity.ts)
  return db.immediate(() => {
    // the password was checked against what was stored then: changed since (a reset, a change
    // elsewhere), the old one lets nobody in
    if (db.users.passwordHash(account.id) !== stored)
      throw new HttpError('unauthenticated', 'The email address or the password is not right.');
    audit(db, account.id, client, { action: 'sign-in', target: accountTarget(db, account.id) });
    if (rehashed) db.users.setPasswordHash(account.id, rehashed);
    settle(account.id);
    return account.id;
  });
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
  client: Client,
): Promise<void> {
  notInDemo(core, 'Passwords');
  const { db, passwords, limits } = core;
  limits.password.take(userId);
  const stored = db.users.passwordHash(userId);
  if (!(await passwords.verify(body.currentPassword, stored)))
    throw new HttpError('invalid_request', 'Your current password is not right.', {
      fields: [{ path: 'currentPassword', message: 'is not right' }],
    });
  limits.password.clear(userId);
  const hash = await passwords.hash(body.newPassword);
  db.immediate(() => {
    // the current password was checked against what was stored then
    if (db.users.passwordHash(userId) !== stored)
      throw new HttpError(
        'conflict',
        'Your password was changed while this one was being set, so this was not saved. Sign in again with the new password.',
      );
    db.users.setPasswordHash(userId, hash);
    db.sessions.deleteAllOf(userId, keepSession);
    audit(db, userId, client, { action: 'password-changed', target: accountTarget(db, userId) });
    settle(userId);
  });
}

/**
 * A one-time link to set a new password, for an operator or administrator to
 * pass on (admin.ts records it).
 */
export function createPasswordReset(
  core: IdentityCore,
  userId: string,
  origin: string,
): { link: string; expiresAt: string } {
  const token = newSecret();
  const expiresAt = isoIn(core, RESET_LIFETIME_MS);
  core.db.passwordResets.insert({ userId, tokenHash: hashSecret(token), expiresAt });
  return { link: passwordResetLink(origin, token), expiresAt };
}

/** The reset a token names, if it still works; 404 otherwise. */
function findReset(
  core: IdentityCore,
  token: string,
  client: Client,
): { userId: string; expiresAt: string } {
  core.limits.resetLinks.take(addressKey(client.address));
  const reset = core.db.passwordResets.byTokenHash(hashSecret(token));
  if (!reset || Date.parse(reset.expiresAt) <= core.now()) throw resetGone();
  return reset;
}

function resetGone(): HttpError {
  return new HttpError(
    'not_found',
    'This password-reset link does not work: it was used, or it has expired. Ask for a new one.',
  );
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

/**
 * Set the new password. The link is checked, the password hashed, then the
 * link used up in the write that sets it, so of two people using it together
 * one succeeds and the other gets 404, and a link is never used up by a
 * request that set nothing.
 * Every session and API token of the person ends, and every other reset
 * link: whoever had the old password, or a token made with it, is out.
 */
export async function completePasswordReset(
  core: IdentityCore,
  body: { token: string; password: string },
  client: Client,
): Promise<string> {
  notInDemo(core, 'Passwords');
  const { db } = core;
  findReset(core, body.token, client);
  const hash = await core.passwords.hash(body.password);
  return db.immediate(() => {
    const userId = db.passwordResets.claim(
      hashSecret(body.token),
      new Date(core.now()).toISOString(),
    );
    if (!userId) throw resetGone();
    db.users.setPasswordHash(userId, hash);
    const ended = endAccess(core, userId);
    db.passwordResets.deleteAllOf(userId);
    audit(db, userId, client, {
      action: 'password-reset',
      target: accountTarget(db, userId),
      detail: ended,
    });
    settle(userId);
    return userId;
  });
}

/**
 * Make a person an administrator or a member. The last administrator stays
 * one: an instance nobody can administer has no way back but the database.
 */
export function setInstanceRole(core: IdentityCore, userId: string, role: Me['role']): void {
  const { db } = core;
  db.immediate(() => {
    const account = db.users.account(userId);
    if (account?.role === 'admin' && role !== 'admin' && db.users.countAdmins() === 1)
      throw new HttpError(
        'conflict',
        `${account.email ?? account.name} is the only administrator. Make someone else an administrator first.`,
      );
    db.users.setRole(userId, role);
  });
}

/** End every session and every API token of a person. */
export function endAccess(
  core: IdentityCore,
  userId: string,
): { sessions: number; tokens: number } {
  return core.db.tx(() => ({
    sessions: core.db.sessions.deleteAllOf(userId, null),
    tokens: core.db.apiTokens.deleteAllOf(userId),
  }));
}

/** Without email (D18 comes later) nobody can be sent a link; an administrator makes one instead. */
export function requestPasswordReset(
  core: IdentityCore,
  client: Client,
  email: string,
  origin: string,
): void {
  notInDemo(core, 'Passwords');
  // its own limit: asking for links must not stop anyone using one
  core.limits.resetRequests.take(addressKey(client.address));
  if (!core.settings.email)
    throw new HttpError(
      'conflict',
      'This server cannot send email, so it cannot send a reset link. Ask an administrator for one.',
    );
  // the same work, and the same answer, whether or not the address has an account
  const token = newSecret();
  const tokenHash = hashSecret(token);
  const account = core.db.users.byEmail(email);
  if (!account?.email) return;
  const expiresAt = isoIn(core, RESET_LIFETIME_MS);
  core.db.passwordResets.insert({ userId: account.id, tokenHash, expiresAt });
  queueEmail(core.db, {
    to: account.email,
    subject: 'Choose a new password',
    text: `Someone asked to reset the password of your account.\n\nChoose a new password:\n${passwordResetLink(origin, token)}\n\nThe link works once, for 24 hours. If it was not you, ignore this email: your password has not changed.`,
  });
}
