/**
 * Records that appear in many responses: people, workspaces, files, drafts,
 * change requests, versions and activity events.
 */
import { z } from 'zod';
import { Id, page, Timestamp, UserId } from './common';
import { Anchor, DiffCounts, FileKind, OutputImpact } from './engine';

/** A person, as other people see them. */
export const User = z.object({
  id: UserId,
  name: z.string(),
  title: z.string(),
  team: z.string(),
  initials: z.string(),
  color: z.string(),
});
export type User = z.infer<typeof User>;

/** People by id, sent with most pages so names can be shown without another request. */
export const UsersById = z.partialRecord(z.string(), User);
export type UsersById = z.infer<typeof UsersById>;

/** A list answer and the people its items name, by id: the same on every page of it. */
export function withPeople<S extends z.ZodRawShape>(
  list: z.ZodObject<S>,
): z.ZodObject<S & { users: typeof UsersById }> {
  return z.object({ ...list.shape, users: UsersById });
}

/** One page of a list, with the people its items name. */
export function peoplePage<T extends z.ZodType>(
  item: T,
): z.ZodObject<{
  items: z.ZodArray<T>;
  nextCursor: z.ZodNullable<z.ZodString>;
  users: typeof UsersById;
}> {
  return withPeople(page(item));
}

export const RequestStatus = z.enum(['open', 'merged', 'closed']);
export type RequestStatus = z.infer<typeof RequestStatus>;
export const DraftStatus = z.enum(['active', 'merged', 'closed']);
export type DraftStatus = z.infer<typeof DraftStatus>;
/** How a version's file was produced: uploaded as is, copied, patched in place, or rebuilt. */
export const WriteMode = z.enum(['upload', 'copy', 'patch', 'rebuild']);
export type WriteMode = z.infer<typeof WriteMode>;
/** How a merge wrote the merged file. */
export const MergeWriter = z.enum(['copy', 'patch', 'rebuild']);
export type MergeWriter = z.infer<typeof MergeWriter>;
/** How a version came to be: the first upload, an upload to a draft, the in-browser editor, a merge. */
export const VersionSource = z.enum(['initial', 'upload', 'editor', 'merge']);
export type VersionSource = z.infer<typeof VersionSource>;

export const WorkspaceRecord = z.object({
  id: Id,
  name: z.string(),
  description: z.string(),
  requiredApprovals: z.number().int().min(0),
  requireChecks: z.boolean(),
  dismissStaleApprovals: z.boolean(),
  /** impact rule: a move of more than this many basis points in a percentage output... */
  impactBps: z.number().int().nullable(),
  /** ...needs approval from this person */
  impactApprover: UserId.nullable(),
  /** only owners may merge, not editors */
  onlyOwnersMerge: z.boolean(),
  /** two edits to different sentences of one Word paragraph are combined, not asked about (on by default) */
  combineWords: z.boolean(),
  /** reported checks, by name, that must have passed before merging */
  requiredChecks: z.array(z.string()),
  /**
   * for a required check, the account whose reports alone count for it; with none named, anyone's
   * but the change request's author's
   */
  requiredCheckReporters: z.partialRecord(z.string(), UserId),
  /** goes up with each change of the settings: a change names the one it was based on */
  settingsRevision: z.number().int().positive(),
  createdAt: Timestamp,
});
export type WorkspaceRecord = z.infer<typeof WorkspaceRecord>;

export const FileRecord = z.object({
  id: Id,
  workspaceId: Id,
  name: z.string(),
  kind: FileKind,
  createdBy: UserId,
  createdAt: Timestamp,
  mainVersionId: Id,
});
export type FileRecord = z.infer<typeof FileRecord>;

export const DraftRecord = z.object({
  id: Id,
  fileId: Id,
  name: z.string(),
  createdBy: UserId,
  createdAt: Timestamp,
  baseVersionId: Id,
  headVersionId: Id,
  status: DraftStatus,
});
export type DraftRecord = z.infer<typeof DraftRecord>;

export const ChangeRequestRecord = z.object({
  id: Id,
  /** numbered per workspace, like pull requests per repository */
  number: z.number().int().positive(),
  workspaceId: Id,
  fileId: Id,
  draftId: Id,
  title: z.string(),
  description: z.string(),
  authorId: UserId,
  status: RequestStatus,
  createdAt: Timestamp,
  updatedAt: Timestamp,
  mergedAt: Timestamp.nullable(),
  mergedBy: UserId.nullable(),
  mergeVersionId: Id.nullable(),
});
export type ChangeRequestRecord = z.infer<typeof ChangeRequestRecord>;

/** A version as the API shows it: the stored row with its content hash named `sha256`. */
export const VersionView = z.object({
  id: Id,
  fileId: Id,
  number: z.number().int().positive(),
  /** null for versions on Main */
  draftId: Id.nullable(),
  message: z.string(),
  authorId: UserId,
  createdAt: Timestamp,
  changeRequestId: Id.nullable(),
  source: VersionSource,
  tag: z.string().nullable(),
  size: z.number().int().min(0),
  originalName: z.string().nullable(),
  writeMode: WriteMode.nullable(),
  /**
   * what reading or writing this version could not represent or check, one
   * sentence each: content the engine does not compare, tracked changes it
   * read as accepted, formulas it could not recalculate
   */
  notices: z.array(z.string()),
  locked: z.boolean(),
  lockedBy: UserId.nullable(),
  lockedAt: Timestamp.nullable(),
  sha256: z.string().regex(/^[a-f0-9]{64}$/),
});
export type VersionView = z.infer<typeof VersionView>;

/** One decision recorded when a change request was merged. */
export const ResolvedConflict = z.object({
  id: z.string(),
  sheet: z.string(),
  location: z.string(),
  label: z.string().optional(),
  choice: z.string().optional(),
});
export type ResolvedConflict = z.infer<typeof ResolvedConflict>;

/**
 * The payload of an activity event. Which fields are present depends on the
 * event type (`cr.merged` carries `number` and `conflictsResolved`, `version.locked`
 * carries `number` and `tag`, and so on).
 */
export const EventData = z.object({
  name: z.string().optional(),
  title: z.string().optional(),
  number: z.number().optional(),
  message: z.string().optional(),
  source: z.string().optional(),
  reviewers: z.array(z.string()).optional(),
  users: z.array(z.string()).optional(),
  body: z.string().optional(),
  excerpt: z.string().optional(),
  commentId: z.number().optional(),
  /** a reported check's result (`cr.check_reported`) */
  status: z.string().optional(),
  passed: z.number().optional(),
  failed: z.number().optional(),
  notRun: z.number().optional(),
  total: z.number().optional(),
  tag: z.string().nullable().optional(),
  label: z.string().optional(),
  sheet: z.string().optional(),
  /** `file.row_key`: the column the sheet's rows are matched by (1-based); null when cleared */
  column: z.number().int().nullable().optional(),
  /** `file.row_key`: the column it was matched by before; null when there was none */
  previousColumn: z.number().int().nullable().optional(),
  addr: z.string().optional(),
  text: z.string().optional(),
  matchText: z.string().optional(),
  writer: MergeWriter.optional(),
  note: z.string().nullable().optional(),
  residue: z.array(z.string()).optional(),
  /** how many in `residue`, when it shows only its first EVENT_ENTRIES_SHOWN */
  residueCount: z.number().int().min(0).optional(),
  /** a refused merge's: the engine's way through, when it has one for what made the file fail */
  wayThrough: z.string().optional(),
  confirmed: z
    .object({ fromMain: z.number(), fromDraft: z.number(), decisions: z.number() })
    .optional(),
  mainMoved: z.boolean().optional(),
  conflictsResolved: z.number().optional(),
  /** `cr.merged`: how many conflicts were decided each way (main, branch, base, keep, delete, both, custom) */
  choices: z.record(z.string(), z.number().int().min(0)).optional(),
  /** `cr.merged`: the SHA-256 of the decisions' `decisionsText`; the decisions are kept with the merge */
  decisionsDigest: z.string().optional(),
  /**
   * no longer sent: `cr.merged` events once listed every decision here. They now give
   * `conflictsResolved`, `choices` and `decisionsDigest`; the decisions are in the evidence pack
   * and `GET /change-requests/:id/conflicts/:conflictId`
   */
  resolutions: z.array(ResolvedConflict).optional(),
  /** the version an event made or is about */
  versionId: Id.optional(),
  draftId: Id.optional(),
  /** a reply's thread */
  parentId: Id.nullable().optional(),
  /** where a new thread is pinned; null for a general comment or a reply */
  anchor: Anchor.nullable().optional(),
  /** why the system did something (`cr.approvals_dismissed`) */
  reason: z.string().optional(),
  /** what the merge writer reported (`cr.merge_verified`) */
  notices: z.array(z.string()).optional(),
  /** how many in `notices`, when it shows only its first EVENT_ENTRIES_SHOWN */
  noticesCount: z.number().int().min(0).optional(),
});
export type EventData = z.infer<typeof EventData>;

export const ActivityEvent = z.object({
  id: Id,
  workspaceId: Id.nullable(),
  fileId: Id.nullable(),
  crId: Id.nullable(),
  type: z.string(),
  actorId: UserId.nullable(),
  data: EventData,
  createdAt: Timestamp,
});
export type ActivityEvent = z.infer<typeof ActivityEvent>;

/**
 * What a read could not work out, said instead of failing the read: the
 * page answers, and says this where the work would have shown.
 *  - `too_large`: over a limit (the merge budget, a limit on files, the
 *    memory one task may take); it holds until the files change, and
 *    `message` says which limit and what to do instead. Asking again
 *    cannot change it.
 *  - `timed_out`: the work ran out of the time one task may take, which
 *    depends on how busy the server was; asking again (or acting) tries again
 *    and may work.
 *  - `unreadable`: the engine refused one of the files as invalid.
 *  - `not_checked`: the work stopped (a worker stopped, the server was busy);
 *    asking again tries again.
 */
export const Refusal = z.object({
  kind: z.enum(['too_large', 'timed_out', 'unreadable', 'not_checked']),
  message: z.string(),
});
export type Refusal = z.infer<typeof Refusal>;

/**
 * What changed between two versions, as stored for lists (counts are null
 * when nothing did, or when `refusal` says they could not be compared). `counts.items` is how many other items changed: defined
 * names, notes, validation and formatting rules, sheet order and visibility,
 * headers, footers and notes; `counts.changes` is the engine's count of every entry its comparison lists.
 */
export const DiffSummary = z.object({
  kind: FileKind,
  counts: DiffCounts.nullable(),
  summary: z.string(),
  /**
   * set when the two could not be compared: `counts` is then null and `summary` is its message;
   * or, with `earlier`, when the counts are an earlier comparison's and this one is not made yet
   */
  refusal: Refusal.nullable(),
  /**
   * `counts` and `summary` were stored by the comparison as it was before it changed (another
   * way of counting, or row keys taken): shown rather than nothing, until it is compared again
   */
  earlier: z.literal(true).optional(),
});
export type DiffSummary = z.infer<typeof DiffSummary>;

/** What a draft, change request or merge does to the key outputs. */
export const Impact = z.object({
  mode: z.enum(['draft', 'merge', 'merged', 'since']),
  from: z.string(),
  to: z.string(),
  rows: z.array(OutputImpact),
  note: z.string().nullable(),
});
export type Impact = z.infer<typeof Impact>;
