/** What every part of identity shares: the database, settings, password hashing and rate limits. */
import {
  COMPARISONS_PER_PERSON,
  PARSES_PER_PERSON,
  FINDS_PER_PERSON,
  SHEET_WINDOWS_PER_PERSON,
  TRACES_PER_PERSON,
} from '../../shared/api/versions';
import type { Db } from '../db';
import { HttpError } from '../errors';
import type { Passwords } from './passwords';
import { RateLimit } from './rate-limit';
import { EDITS_PER_PERSON, REBASE_PREVIEWS_PER_PERSON } from '../../shared/api/drafts';
import {
  COMMENTS_PER_PERSON,
  CONFLICT_READS_PER_PERSON,
  MERGED_DIFFS_PER_PERSON,
  REVIEWS_PER_PERSON,
} from '../../shared/api/change-requests';
import { EVIDENCE_PACKS_PER_PERSON, EVIDENCE_PAGES_PER_PERSON } from '../../shared/api/evidence';

const MINUTE = 60_000;

/** Who is on the other end of a request, for sessions and rate limits. */
export interface Client {
  /** network address (behind a proxy, as COUNTERSIGN_TRUST_PROXY allows) */
  address: string;
  /** the browser and system in a few words, or empty */
  device: string;
  /** the request's id, for the audit log (D16) */
  requestId?: string;
}

export interface IdentitySettings {
  sessionIdleMs: number;
  sessionMaxMs: number;
  demo: boolean;
  /** the instance sends email (D18): invitation and reset links go by email, not to whoever made them */
  email?: boolean;
  /** workspaces one account that is not an administrator may create, in all (WORKSPACES_PER_PERSON by default) */
  workspacesPerPerson?: number;
}

/** Workspaces a member may create in all, unless COUNTERSIGN_WORKSPACES_PER_PERSON says otherwise. */
export const WORKSPACES_PER_PERSON = 20;

/** One set per server, so tests get their own. */
export function identityLimits(
  now: () => number,
  /** each allowance this many times over: everyone at one address in the demo together */
  times = 1,
  /** said after what is limited, in the refusal */
  whose = '',
): Record<LimitName, RateLimit> {
  const make = (max: number, minutes: number, what: string): RateLimit =>
    new RateLimit(max * times, minutes * MINUTE, what + whose, now);
  return {
    // failures only: a success takes its attempt back. Ten per account from one address, so a
    // stranger cannot lock the owner out from theirs; a hundred per account from everywhere,
    // a ceiling only many addresses together can reach
    signInByAddress: make(30, 15, 'Too many sign-in attempts from this network address'),
    signInByAccountAndAddress: make(
      10,
      15,
      'Too many sign-in attempts for this account from this network address',
    ),
    signInByAccount: make(100, 15, 'Too many sign-in attempts for this account'),
    setup: make(10, 15, 'Too many attempts'),
    password: make(10, 15, 'Too many password attempts'),
    resetLinks: make(20, 15, 'Too many attempts with password-reset links'),
    resetRequests: make(20, 15, 'Too many requests for a password-reset link'),
    invitationLinks: make(30, 15, 'Too many attempts with invitation links'),
    invite: make(50, 60, 'Too many invitations sent'),
    demoSignIn: make(120, 1, 'Too many changes of person'),
    // every upload costs a parse in a worker: per account, or per address without one (D15)
    uploads: make(120, 15, 'Too many uploads'),
    // comparing two files stores nothing and needs no workspace: limited separately, per person
    compare: make(60, 15, 'Too many comparisons'),
    // each saves a version, which costs engine work: per person
    edits: make(EDITS_PER_PERSON.max, EDITS_PER_PERSON.minutes, 'Too many versions saved'),
    // each works out edits and a merge, stored nowhere: per person
    rebasePreviews: make(
      REBASE_PREVIEWS_PER_PERSON.max,
      REBASE_PREVIEWS_PER_PERSON.minutes,
      'Too many previews',
    ),
    // reads that cost engine work or a page of hashing: per person, after the access check
    conflictReads: make(
      CONFLICT_READS_PER_PERSON.max,
      CONFLICT_READS_PER_PERSON.minutes,
      'Too many conflicts asked for',
    ),
    evidencePacks: make(
      EVIDENCE_PACKS_PER_PERSON.max,
      EVIDENCE_PACKS_PER_PERSON.minutes,
      'Too many evidence packs asked for',
    ),
    evidencePages: make(
      EVIDENCE_PAGES_PER_PERSON.max,
      EVIDENCE_PAGES_PER_PERSON.minutes,
      'Too many pages of evidence asked for',
    ),
    mergedDiffs: make(
      MERGED_DIFFS_PER_PERSON.max,
      MERGED_DIFFS_PER_PERSON.minutes,
      'Too many merged-file comparisons asked for',
    ),
    sheetWindows: make(
      SHEET_WINDOWS_PER_PERSON.max,
      SHEET_WINDOWS_PER_PERSON.minutes,
      'Too many parts of sheets asked for',
    ),
    traces: make(TRACES_PER_PERSON.max, TRACES_PER_PERSON.minutes, 'Too many traces asked for'),
    finds: make(FINDS_PER_PERSON.max, FINDS_PER_PERSON.minutes, 'Too many searches'),
    comparisons: make(
      COMPARISONS_PER_PERSON.max,
      COMPARISONS_PER_PERSON.minutes,
      'Too many comparisons asked for',
    ),
    parses: make(
      PARSES_PER_PERSON.max,
      PARSES_PER_PERSON.minutes,
      'Too many files read again for what you asked for',
    ),
    // each writes a row others are told of: per person
    comments: make(COMMENTS_PER_PERSON.max, COMMENTS_PER_PERSON.minutes, 'Too many comments'),
    reviews: make(REVIEWS_PER_PERSON.max, REVIEWS_PER_PERSON.minutes, 'Too many reviews'),
    // each writes a workspace and an audit row: per person
    createWorkspace: make(20, 60, 'Too many workspaces created'),
  };
}

export type LimitName =
  | 'signInByAddress'
  | 'signInByAccountAndAddress'
  | 'signInByAccount'
  | 'setup'
  | 'password'
  | 'resetLinks'
  | 'resetRequests'
  | 'invitationLinks'
  | 'invite'
  | 'demoSignIn'
  | 'uploads'
  | 'compare'
  | 'edits'
  | 'rebasePreviews'
  | 'conflictReads'
  | 'evidencePacks'
  | 'evidencePages'
  | 'mergedDiffs'
  | 'sheetWindows'
  | 'traces'
  | 'finds'
  | 'comparisons'
  | 'parses'
  | 'comments'
  | 'reviews'
  | 'createWorkspace';

export interface IdentityCore {
  db: Db;
  passwords: Passwords;
  limits: Record<LimitName, RateLimit>;
  /**
   * in the demo, where one address may act as each sample person in turn, everyone at an address
   * together: twice one person's (DEMO_ADDRESS_TIMES)
   */
  addressLimits: Record<LimitName, RateLimit>;
  settings: IdentitySettings;
  now(): number;
}

/** How many people's allowance everyone at one address in the demo has together. */
export const DEMO_ADDRESS_TIMES = 2;

/** The time `ms` from now, as stored. */
export function isoIn(core: IdentityCore, ms: number): string {
  return new Date(core.now() + ms).toISOString();
}

/** Refuse what the demo turns off (D9): there are no accounts in it. */
export function notInDemo(core: IdentityCore, what: string): void {
  if (core.settings.demo) throw new HttpError('forbidden', `${what} are turned off in the demo.`);
}
