/** What every part of identity shares: the database, settings, password hashing and rate limits. */
import type { Db } from '../db';
import { HttpError } from '../errors';
import type { Passwords } from './passwords';
import { RateLimit } from './rate-limit';

const MINUTE = 60_000;

/** Who is on the other end of a request, for sessions and rate limits. */
export interface Client {
  /** network address (behind a proxy, as COUNTERSIGN_TRUST_PROXY allows) */
  address: string;
  /** the browser and system in a few words, or empty */
  device: string;
}

export interface IdentitySettings {
  sessionIdleMs: number;
  sessionMaxMs: number;
  demo: boolean;
}

/** One set per server, so tests get their own. */
export function identityLimits(now: () => number): Record<LimitName, RateLimit> {
  const make = (max: number, minutes: number, what: string): RateLimit =>
    new RateLimit(max, minutes * MINUTE, what, now);
  return {
    signInByAddress: make(30, 15, 'Too many sign-in attempts from this network address'),
    signInByAccount: make(10, 15, 'Too many sign-in attempts for this account'),
    setup: make(10, 15, 'Too many attempts'),
    password: make(10, 15, 'Too many password attempts'),
    resetLinks: make(20, 15, 'Too many attempts with password-reset links'),
    invitationLinks: make(30, 15, 'Too many attempts with invitation links'),
    invite: make(50, 60, 'Too many invitations sent'),
    demoSignIn: make(120, 1, 'Too many changes of person'),
  };
}

export type LimitName =
  | 'signInByAddress'
  | 'signInByAccount'
  | 'setup'
  | 'password'
  | 'resetLinks'
  | 'invitationLinks'
  | 'invite'
  | 'demoSignIn';

export interface IdentityCore {
  db: Db;
  passwords: Passwords;
  limits: Record<LimitName, RateLimit>;
  settings: IdentitySettings;
  now(): number;
}

/** The time `ms` from now, as stored. */
export function isoIn(core: IdentityCore, ms: number): string {
  return new Date(core.now() + ms).toISOString();
}

/** Refuse what the demo turns off (D9): there are no accounts in it. */
export function notInDemo(core: IdentityCore, what: string): void {
  if (core.settings.demo) throw new HttpError('forbidden', `${what} are turned off in the demo.`);
}
