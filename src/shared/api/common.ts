/**
 * What every group of endpoints is built from: ids, times, the error body,
 * pages of a list and the empty success reply. README.md explains each.
 */
import { z } from 'zod';
import type { MergeConflict } from '../../engine/browser';

/** The largest id, as many digits as a path may give (IdParam). */
const MAX_ID = 999_999_999_999_999;

/** A record's id. */
export const Id = z.number().int().positive().max(MAX_ID);
export type Id = z.infer<typeof Id>;

/** A record's id as it arrives in a path or a query string. */
export const IdParam = z
  .string()
  .regex(/^[1-9]\d{0,14}$/, 'must be a positive whole number')
  .transform(Number);

/** A flag in a query string, such as `?raw=1`: present or not. */
export const QueryFlag = z.string().max(16).optional();

/** A person's id: a word in the sample data, a random string for accounts. */
export const UserId = z.string().min(1).max(64);
export type UserId = z.infer<typeof UserId>;

/**
 * A check's name (checks.ts): 1 to 64 characters, letters, digits, spaces and
 * `._:/-`, starting with a letter or digit. Names are compared exactly.
 */
export const CheckName = z
  .string()
  .trim()
  .regex(
    /^[A-Za-z0-9][A-Za-z0-9 ._:/-]{0,63}$/,
    'must be 1 to 64 letters, digits, spaces or ._:/- and start with a letter or digit',
  );
export type CheckName = z.infer<typeof CheckName>;

/** At most this many checks a workspace can require by name. */
export const MAX_REQUIRED_CHECKS = 20;

/**
 * A mention in a comment: `@[shown name](user id)`. The app shows `@shown
 * name`; the server notifies the person with that id if they can read the
 * change request, and ignores the mention otherwise.
 */
export const MENTION = /@\[([^\]\n]{1,100})\]\(([A-Za-z0-9_-]{1,64})\)/g;

/** At most this many people are notified by one comment's mentions. */
export const MAX_MENTIONS = 20;

/** The ids a comment mentions, each once, in order. */
export function mentionsIn(body: string): string[] {
  const ids = [...body.matchAll(MENTION)].map((m) => m[2]);
  return [...new Set(ids)];
}

/** How a comment writes a mention of `id`. */
export function mention(name: string, id: string): string {
  return `@[${name.replace(/[\]\n]/g, ' ').slice(0, 100)}](${id})`;
}

/** A UTC instant as `Date.toISOString()` writes it. */
export const Timestamp = z.iso.datetime().max(40);
export type Timestamp = z.infer<typeof Timestamp>;

/** An email address, trimmed and lower-cased so one address is one account. */
export const Email = z
  .string()
  .trim()
  .toLowerCase()
  .max(254)
  .pipe(z.email('must be an email address'));

/** Shortest password accepted (D4). There are no rules about which characters it contains. */
export const MIN_PASSWORD_LENGTH = 10;
/** Long enough for any passphrase or password manager, short enough to hash quickly. */
const MAX_PASSWORD_LENGTH = 256;

export const Password = z
  .string()
  .min(MIN_PASSWORD_LENGTH, `must be at least ${MIN_PASSWORD_LENGTH} characters`)
  .max(MAX_PASSWORD_LENGTH, `must be at most ${MAX_PASSWORD_LENGTH} characters`);

/** A person's name as they want it shown. */
export const PersonName = z.string().trim().min(1, 'must not be empty').max(100);

/** The reply of a call that succeeds without returning a record. */
export const Ok = z.object({ ok: z.literal(true) });
export type Ok = z.infer<typeof Ok>;

// ------------------------------------------------------------------ errors

export const ErrorCode = z.enum([
  'invalid_request',
  'unauthenticated',
  'forbidden',
  'not_found',
  'conflict',
  'too_large',
  'rate_limited',
  'internal',
  'unavailable',
  /** an `Idempotency-Key` used before for a different request */
  'key_reused',
  /** the tab says it acts as someone who is not the one signed in (ACTING_AS_HEADER) */
  'signed_in_as_another',
  /**
   * engine work ran out of time, which depends on how busy the server is:
   * asking again may work (a limit on files is `too_large`, and holds)
   */
  'timed_out',
  /**
   * a browser asked for an answer made for the one who asks (a download, an
   * export, an evidence pack) without saying who its tab shows (ACTING_AS_HEADER)
   */
  'acting_as_required',
  /**
   * an upload whose main part has another content type than the file's
   * extension takes (a macro workbook onto an .xlsx file, a plain one onto an
   * .xlsm, a template, an add-in or a macro document), which Excel or Word
   * would not open: `extensions` names both
   */
  'file_kind_mismatch',
]);
export type ErrorCode = z.infer<typeof ErrorCode>;

/** The HTTP status each error code is sent with. */
export const ERROR_STATUS = {
  invalid_request: 400,
  unauthenticated: 401,
  forbidden: 403,
  not_found: 404,
  conflict: 409,
  too_large: 413,
  rate_limited: 429,
  internal: 500,
  unavailable: 503,
  key_reused: 422,
  signed_in_as_another: 409,
  timed_out: 503,
  acting_as_required: 428,
  file_kind_mismatch: 422,
} as const satisfies Record<ErrorCode, number>;

/**
 * Which conflict a 409 is, for a client to act on without reading the words.
 * Every 409 carries one; `other` is any conflict not listed here.
 */
export const ConflictReason = z.enum([
  /** the draft has a newer version than the one the request was based on */
  'head_moved',
  /** Main changed since the merge was prepared */
  'main_moved',
  /** the change request is closed or merged */
  'request_not_open',
  /** the draft is merged or closed */
  'draft_not_active',
  /** the copy's token was used already or has expired: upload the copy again */
  'copy_expired',
  /** a merge refused by the rules: `blockers` says which */
  'merge_blocked',
  /** a merge refused while conflicts need a decision: `conflicts` lists them */
  'unresolved_conflicts',
  /** the merged file failed its self-check: `residue` says what it found */
  'self_check_failed',
  /** a name, account, membership, lock or open change request that exists already */
  'already_exists',
  /** the file is identical to the draft's latest version */
  'unchanged',
  /** the webhook is turned off: it sends nothing until it is turned on */
  'webhook_inactive',
  /** what the request was based on (a list, a revision) changed since it was shown: look again */
  'changed_since_shown',
  /** the first request with this `Idempotency-Key` is still running: ask again for its answer */
  'in_progress',
  'other',
]);
export type ConflictReason = z.infer<typeof ConflictReason>;

/**
 * `Idempotency-Key`: on a route that stores a version or merges, a key the
 * client makes for one attempt (16 to 128 characters). The first answer for
 * a person's key is kept for `IDEMPOTENCY_HOURS`, and asking again with it
 * gets that answer, so a write whose answer was lost can be asked again
 * safely (docs/api.md).
 */
export const IDEMPOTENCY_HEADER = 'Idempotency-Key';

/** On every answer to a signed-in request: the id of the person it was for. Absent when signed out. */
export const USER_HEADER = 'Countersign-User';

/**
 * Sent by a client that shows one person (a browser tab): the id of that
 * person. A request whose sign-in is someone else (another tab signed out and
 * in) is refused with 409 `signed_in_as_another` before anything else; one
 * signed in as nobody is answered as without it. Optional: scripts and the
 * command line need not send it.
 */
export const ACTING_AS_HEADER = 'Countersign-Acting-As';
export const IDEMPOTENCY_KEY = { min: 16, max: 128 } as const;
export const IDEMPOTENCY_HOURS = 24;
/** Printable ASCII without spaces, as a client makes one (a UUID, random bytes in base64url). */
export const IDEMPOTENCY_KEY_SHAPE = new RegExp(
  `^[\\x21-\\x7e]{${IDEMPOTENCY_KEY.min},${IDEMPOTENCY_KEY.max}}$`,
);

/** A revision a pinned write names (workspace settings, a webhook): counted up from 1. */
export const Revision = z.number().int().positive().max(MAX_ID);

/** What was wrong with one field of a request; `path` is dotted, `reviewers.0`. */
export const FieldIssue = z.object({ path: z.string(), message: z.string() });
export type FieldIssue = z.infer<typeof FieldIssue>;

/** Every failure, from every route. */
export const ErrorBody = z.object({
  /** plain words for a person: what happened and what to do next */
  error: z.string(),
  code: ErrorCode,
  /** on every 409 (code `conflict`): which conflict it is */
  reason: ConflictReason.optional(),
  /** also in the X-Request-Id header and the server log */
  requestId: z.string(),
  /**
   * a request that did not match its schema: what was wrong with each field, the first
   * FIELDS_SHOWN of them, each path clipped to FIELD_PATH_SHOWN characters. Decisions a merge
   * preview or merge does not offer name the first CONFLICTS_PAGE of them. `fieldCount` says how
   * many were wrong in all
   */
  fields: z.array(FieldIssue).optional(),
  fieldCount: z.number().int().min(0).optional(),
  /** a refused merge: the rules not yet met */
  blockers: z.array(z.string()).optional(),
  /**
   * a refused merge: the conflicts that still need a decision, the first CONFLICTS_PAGE of them,
   * clipped as a merge preview clips them (`clipped`); `conflictCount` says how many still do
   */
  conflicts: z.array(z.custom<MergeConflict & { clipped?: true }>()).optional(),
  conflictCount: z.number().int().min(0).optional(),
  /**
   * a merge whose result failed its self-check: what the check found, its first
   * EVENT_ENTRIES_SHOWN entries clipped to TEXT_SHOWN characters; `residueCount` says how many
   * when there are more
   */
  residue: z.array(z.string()).optional(),
  residueCount: z.number().int().min(0).optional(),
  /** `file_kind_mismatch`: the extension the file keeps, and the one the upload's content type is (`other` for none) */
  extensions: z.object({ file: z.string(), upload: z.string() }).optional(),
});
export type ErrorBody = z.infer<typeof ErrorBody>;

// ------------------------------------------------------------------ pages of a list

export const DEFAULT_PAGE_SIZE = 50;
export const MAX_PAGE_SIZE = 200;

/** `?limit=` and `?cursor=` for any list endpoint. */
export const PageQuery = z.object({
  limit: z
    .string()
    .regex(/^\d{1,4}$/, 'must be a whole number')
    .transform(Number)
    .pipe(z.number().int().min(1).max(MAX_PAGE_SIZE))
    .default(DEFAULT_PAGE_SIZE),
  cursor: z.string().max(200).optional(),
});
export type PageQuery = z.infer<typeof PageQuery>;

/**
 * How many items a page's own data carries of each list that grows with use
 * (a workspace's files, a file's versions, a timeline). Past it, the page has
 * a cursor, as `…NextCursor`, for that list's own endpoint.
 */
export const EMBEDDED_PAGE_SIZE = 100;

/** The cursor of the rest of an embedded list, or null when the page has all of it. */
export const NextCursor = z.string().nullable();

/** One page of a list: the items, and the cursor of the next page (null on the last). */
export function page<T extends z.ZodType>(
  item: T,
): z.ZodObject<{ items: z.ZodArray<T>; nextCursor: z.ZodNullable<z.ZodString> }> {
  return z.object({ items: z.array(item), nextCursor: z.string().nullable() });
}
export interface Page<T> {
  items: T[];
  nextCursor: string | null;
}
