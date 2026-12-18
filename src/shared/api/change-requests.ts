/**
 * Change requests: the page, the Changes view, the Word redline, comments,
 * reviews, reviewers, checks, the merge preview and the merge itself,
 * closing and reopening. The evidence pack is in evidence.ts.
 */
import { z } from 'zod';
import { Id, IdParam, NextCursor, Ok, PageQuery, Timestamp, UserId } from './common';
import { endpoint } from './endpoint';
import { WorkspaceAccess } from './members';
import {
  Anchor,
  CheckFinding,
  DiffCounts,
  CommentAnchor,
  FileKind,
  Interaction,
  MergeConflict,
  ShownConflict,
  MergeStats,
  Pos,
  SelfCheck,
} from './engine';
import {
  ActivityEvent,
  ChangeRequestRecord,
  DraftRecord,
  FileRecord,
  Impact,
  MergeWriter,
  peoplePage,
  Refusal,
  UsersById,
  VersionView,
  WorkspaceRecord,
} from './records';
import { DocxComparison, XlsxComparison, XlsxDiffOnly } from './versions';
import { EvidenceConflict } from './evidence';
import { RowKey } from './files';

export const ReviewerState = z.object({
  userId: UserId,
  state: z.enum(['approved', 'changes_requested', 'dismissed', 'pending']),
  at: Timestamp.nullable(),
  body: z.string(),
  requiredByRule: z.boolean(),
  versionNumber: z.number().int().nullable(),
  versionSha: z.string().nullable(),
  /** approved an earlier draft version than the one under review */
  stale: z.boolean(),
  dismissedReason: z.string().nullable(),
  /**
   * whether this approval counts toward the approvals the merge needs, worked out now: false for
   * an approval by someone who wrote part of the change, or of a version the draft has moved on
   * from; true for anything that is not an approval
   */
  counts: z.boolean(),
  /** why an approval does not count, in a sentence; null when it counts */
  notCountedReason: z.string().nullable(),
});
export type ReviewerState = z.infer<typeof ReviewerState>;

/**
 * `not-run`: the check could not run on this file, for example because recalculating it would
 * take too long (D14); its summary gives the reason. It has not passed: where checks must pass,
 * it blocks the merge as a failure does.
 */
export const CheckStatus = z.enum(['running', 'passed', 'failed', 'neutral', 'not-run']);

export const CheckRun = z.object({
  id: Id,
  checkKey: z.string(),
  name: z.string(),
  status: CheckStatus,
  summary: z.string(),
  details: z.array(CheckFinding),
  runner: z.string(),
  startedAt: Timestamp,
  completedAt: Timestamp.nullable(),
  /** `built-in`: run by this instance; `reported`: reported through the API by another system (checks.ts) */
  source: z.enum(['built-in', 'reported']),
  /** a reported check's link to its full result */
  detailsUrl: z.string().nullable(),
  /** who reported it; null for a built-in check */
  reportedBy: UserId.nullable(),
  /**
   * whether it counts for the merge rules: false for a report by the change request's author, or
   * by anyone but the account a required check names. A name can be listed twice: its latest report
   * that counts, and a newer one that does not.
   */
  counts: z.boolean(),
});
export type CheckRun = z.infer<typeof CheckRun>;

/**
 * A built-in check run at merge time on Main's version (base) and the merged
 * file read back from the written bytes (head): "Nothing is lost in writing".
 */
export const MergeTimeCheck = z.object({
  key: z.string(),
  name: z.string(),
  status: CheckStatus,
  summary: z.string(),
  findings: z.array(CheckFinding),
});
export type MergeTimeCheck = z.infer<typeof MergeTimeCheck>;

/** Changes that do not overlap but meet in the formulas, so the merged numbers are new. */
export const Interactions = z.object({
  pairs: z.array(Interaction),
  sharedOutputs: z.array(z.string()),
  /**
   * set when the workbook was too large to trace which key outputs both sides
   * feed: `sharedOutputs` is then empty, and this says why in one sentence
   */
  notice: z.string().optional(),
});
export type Interactions = z.infer<typeof Interactions>;

/**
 * What a merge did not carry is kept and sent bounded, however long the
 * engine's list: at most this many entries, each at most
 * `NOT_CARRIED_ENTRY_CHARS` characters, beside `notCarriedCount`, the number
 * the engine found.
 */
export const NOT_CARRIED_SHOWN = 50;
// the engine groups each sheet's items into one sentence of at most 1,000 characters
export const NOT_CARRIED_ENTRY_CHARS = 1000;

/**
 * How many things a merge did not carry in all, as the engine counts them (its own total when it
 * gives one, which its entries may only partly name); present with `notCarried`. Not the number
 * of entries: one entry can name several things.
 */
const NotCarriedCount = z.number().int().min(0).optional();

/** The latest merge attempt. */
export const MergeRecord = z.object({
  id: Id,
  createdAt: Timestamp,
  mergedBy: UserId,
  writer: MergeWriter.nullable(),
  notices: z.array(z.string()),
  selfCheck: SelfCheck.nullable(),
  /**
   * what the merged file does not hold: parts a rebuild dropped ("1 chart"), and sentences
   * naming draft changes the merge could not carry, whichever writer wrote it (absent from
   * merges recorded before it was kept)
   */
  lost: z.array(z.string()).optional(),
  /** cells written with their old value, which may be out of date */
  notRecalculated: z.array(z.string()).optional(),
  /**
   * what a side changed that the merged file does not have, found by the self-check:
   * formatting and parts beyond the cells, each named by place. Not blocking; shown with
   * `lost`. At most `NOT_CARRIED_SHOWN` of them; absent from merges recorded before it was kept
   */
  notCarried: z.array(z.string()).optional(),
  notCarriedCount: NotCarriedCount,
  /** checks run on Main and the merged file */
  mergeChecks: z.array(MergeTimeCheck).optional(),
});
export type MergeRecord = z.infer<typeof MergeRecord>;

/** Which writer a merge would use, and what to warn about before merging. */
export const WriterPlan = z.object({
  writer: MergeWriter,
  notices: z.array(z.string()),
  reason: z.string().optional(),
});
export type WriterPlan = z.infer<typeof WriterPlan>;

export const CommentReply = z.object({
  id: Id,
  authorId: UserId,
  body: z.string(),
  createdAt: Timestamp,
});
export type CommentReply = z.infer<typeof CommentReply>;

/** A comment thread, its anchor followed onto the latest draft version. */
export const CommentThread = z.object({
  id: Id,
  crId: Id,
  authorId: UserId,
  body: z.string(),
  createdAt: Timestamp,
  anchor: Anchor.nullable(),
  originalAnchor: Anchor.nullable(),
  /** the cell or paragraph it was left on no longer exists */
  outdated: z.boolean(),
  resolved: z.boolean(),
  resolvedBy: UserId.nullable(),
  /** oldest first: the first `EMBEDDED_PAGE_SIZE` */
  replies: z.array(CommentReply),
  /** the rest: `GET /comments/:id/replies?cursor=` */
  repliesNextCursor: NextCursor,
});
export type CommentThread = z.infer<typeof CommentThread>;

/** A comment as it was stored. */
export const CommentRecord = z.object({
  id: Id,
  crId: Id,
  /** set on replies; threads are one level deep */
  parentId: Id.nullable(),
  authorId: UserId,
  body: z.string(),
  anchor: Anchor.nullable(),
  versionId: Id.nullable(),
  createdAt: Timestamp,
  /** the people its mentions notified (`MENTION` in common.ts) */
  mentions: z.array(UserId),
});
export type CommentRecord = z.infer<typeof CommentRecord>;

/** The workspace's impact rule applied to one change request. */
export const ImpactRule = z.object({
  bps: z.number(),
  approver: UserId,
  approverName: z.string(),
  approverTitle: z.string().optional(),
  applies: z.boolean(),
  /** the outputs that move more than the rule allows */
  triggered: z.array(
    z.object({ id: Id, label: z.string(), bps: z.number().nullable(), deltaText: z.string() }),
  ),
  satisfied: z.boolean(),
});
export type ImpactRule = z.infer<typeof ImpactRule>;

export const ChangeRequestPageData = z.object({
  /** your role here and what it allows (members.ts) */
  access: WorkspaceAccess,
  cr: ChangeRequestRecord,
  /**
   * another change request open on the same draft, when this one is not
   * open: it cannot be reopened while that one is (`access.refusals.reopen`)
   */
  openRequestId: Id.nullable(),
  file: FileRecord,
  workspace: WorkspaceRecord,
  draft: DraftRecord,
  base: VersionView,
  head: VersionView,
  main: VersionView,
  mergedVersion: VersionView.nullable(),
  /** null when the request is not open, or while the merged file is still being checked */
  writerPlan: WriterPlan.nullable(),
  interactions: Interactions.nullable(),
  mergeRecord: MergeRecord.nullable(),
  /** everyone with a review to show: those asked, those who reviewed anyway, and the rule's approver */
  reviewers: z.array(ReviewerState),
  /**
   * who is asked to review: the list `PUT /change-requests/:id/reviewers` replaces, to send as
   * its `shownReviewers`
   */
  askedReviewers: z.array(UserId),
  approvals: z.number().int().min(0),
  required: z.number().int().min(0),
  blockers: z.array(z.string()),
  /**
   * the file the merge would write is still being written and checked: the
   * blockers say so, merging is held, and asking again finds the answer
   */
  checkingMergedFile: z.boolean(),
  /**
   * what merging now would not carry, as the merge page has it (`MergePreview.notCarried`)
   * with no conflict decided: empty when Main has not moved. Absent while it is not known:
   * conflicts undecided, the merged file still being checked, or a merge that cannot be
   * worked out; and on a request that is not open (`mergeRecord` keeps what a merge did not carry)
   */
  notCarried: z.array(z.string()).optional(),
  notCarriedCount: NotCarriedCount,
  /**
   * set when the merge of an open request cannot be worked out: over the
   * merge budget (`too_large`), a file the engine refuses, or work that
   * stopped (`not_checked`, asking again tries again). Merging is not
   * possible: its message is also `blockers[0]`. `writerPlan` and
   * `interactions` are then null and `merge.conflicts` 0, and `impact` is
   * the draft's own changes; the rest of the page is as ever. The preview
   * and the merge answer the refusal itself (413 `too_large` for the budget).
   */
  mergeRefusal: Refusal.nullable(),
  rule: ImpactRule.nullable(),
  /** null when there are no key outputs, or when even the draft's own changes could not be worked out */
  impact: Impact.nullable(),
  checks: z.array(CheckRun),
  requireChecks: z.boolean(),
  /** checks the workspace requires by name that have not passed on the version under review */
  expectedChecks: z.array(z.string()),
  /** the newest `EMBEDDED_PAGE_SIZE` events, shown oldest first */
  timeline: z.array(ActivityEvent),
  /** earlier events: `GET /change-requests/:id/timeline?cursor=` */
  timelineNextCursor: NextCursor,
  /** the draft's newest versions (`EMBEDDED_PAGE_SIZE`), shown oldest first */
  versions: z.array(VersionView),
  /** earlier versions: `GET /drafts/:id/versions?cursor=` */
  versionsNextCursor: NextCursor,
  /** what the draft changes; `changesRefusal.message` when it could not be compared */
  summary: z.string(),
  /** null only when `changesRefusal` is set */
  counts: DiffCounts.nullable(),
  /**
   * set when the draft could not be compared with its starting point (a
   * limit on files lowered below it, work that stopped): `summary` is its
   * message and `counts` null
   */
  changesRefusal: Refusal.nullable(),
  merge: z.object({
    mainMoved: z.boolean(),
    conflicts: z.number().int().min(0),
    mainVersionsSince: z.number().int().min(0),
  }),
  /** the newest `EMBEDDED_PAGE_SIZE` threads, shown oldest first */
  threads: z.array(CommentThread),
  /** earlier threads: `GET /change-requests/:id/threads?cursor=` */
  threadsNextCursor: NextCursor,
  /** whole counts, for what the page shows as numbers */
  totals: z.object({
    threads: z.number().int().min(0),
    resolvedThreads: z.number().int().min(0),
    versions: z.number().int().min(0),
    timeline: z.number().int().min(0),
  }),
  users: UsersById,
});
export type ChangeRequestPageData = z.infer<typeof ChangeRequestPageData>;

/** Where a key output sits in the two versions a diff compares. */
export const KeyOutputPlacement = z.object({
  id: Id,
  label: z.string(),
  before: Pos.nullable(),
  after: Pos.nullable(),
});
export type KeyOutputPlacement = z.infer<typeof KeyOutputPlacement>;

const DiffExtra = {
  from: VersionView,
  to: VersionView,
  /**
   * the row keys this comparison was made by (R3): a merged request's are those its merge went by,
   * whatever the file's are now; any other's are the file's
   */
  rowKeys: z.array(RowKey),
  /** true for a merged request, whose keys are fixed: a picker for them changes nothing here */
  rowKeysFixed: z.boolean(),
  /** workbooks only */
  outputs: z.array(KeyOutputPlacement).nullable(),
  /** the newest threads, shown oldest first; earlier ones: `GET /change-requests/:id/threads?cursor=` */
  threads: z.array(CommentThread),
  threadsNextCursor: NextCursor,
  users: UsersById,
};
/**
 * The Changes view when the two versions could not be compared (a limit on
 * files lowered below them, work that stopped): what stopped it, in place of
 * the diff. The threads are as ever.
 */
export const RefusedComparison = z.object({
  kind: z.literal('refused'),
  fileKind: FileKind,
  refusal: Refusal,
  ...DiffExtra,
});
export const ChangeRequestDiff = z.discriminatedUnion('kind', [
  XlsxDiffOnly.extend(DiffExtra),
  DocxComparison.extend(DiffExtra),
  RefusedComparison,
]);
export type ChangeRequestDiff = z.infer<typeof ChangeRequestDiff>;

/**
 * the most decisions one request may carry, sent (`resolutions`) or held (`held`): more than
 * the conflicts of any merge a request body can name
 */
export const DECISIONS_MOST = 100_000;

/** Conflict id to decision: one of the conflict's option keys (main, branch, base, keep, delete, both), or `custom:<typed input>`. */
export const Resolutions = z.record(z.string().max(200), z.string().max(32_767));

const Decided = z.strictObject({ resolutions: Resolutions.default({}) });

/**
 * What a merge preview is asked about: the conflict decisions, all of them, and which page of
 * the conflicts to show (`CONFLICTS_PAGE` of them from `conflictsFrom`).
 */
export const PreviewBody = Decided.extend({
  conflictsFrom: z.number().int().min(0).max(1_000_000).default(0),
  /**
   * ids of decisions the page holds but does not send (set aside until their page is seen):
   * never decided or checked, only matched against this preview's conflicts (`gone`)
   */
  held: z.array(z.string().max(200)).max(DECISIONS_MOST).default([]),
});

/**
 * A merge names what the person was shown, the versions of Main and of the
 * draft the preview was worked out on (`MergePreview`). If either is no
 * longer the newest, the merge is refused with 409 (`main_moved` or
 * `head_moved`) and nothing changes: ask for the preview again.
 */
export const MergeBody = Decided.extend({
  mainVersionId: Id,
  draftVersionId: Id,
  /**
   * the preview's `combineWords`, the setting its conflicts were found with: if the workspace's
   * setting now gives another, 409 `changed_since_shown` and nothing changes. Optional for
   * clients made before it; either way a decision for a conflict the merge no longer has (the
   * setting or the files changed since) is refused the same way, never dropped
   */
  combineWords: z.boolean().nullable().optional(),
});

/** A set of decisions (conflict id to decision) as one text: the same decisions, in any order, give the same. */
export function decisionsText(resolutions: Readonly<Record<string, string>>): string {
  return JSON.stringify(
    Object.entries(resolutions).toSorted(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)),
  );
}

/**
 * The token naming a set of decisions, as a merge preview gives it back in `decisions`: the
 * same decisions, in any order, give the same token, of the same length however many there
 * are (a 106-bit hash of `decisionsText`, worked out alike in the browser). A page compares the
 * preview's with the token of the decisions it holds now; while they differ, the preview is
 * not for them. It names, and never stands in for, the decisions a merge is sent.
 */
export function decisionsToken(resolutions: Readonly<Record<string, string>>): string {
  const text = decisionsText(resolutions);
  return `d:${hash53(text, 0x9e3779b9)}${hash53(text, 0x85ebca6b)}`;
}

/** A 53-bit hash of `text` from `seed` (cyrb53), as 14 hex digits. */
function hash53(text: string, seed: number): string {
  let h1 = 0xdeadbeef ^ seed;
  let h2 = 0x41c6ce57 ^ seed;
  for (let i = 0; i < text.length; i++) {
    const unit = text.charCodeAt(i);
    h1 = Math.imul(h1 ^ unit, 2_654_435_761);
    h2 = Math.imul(h2 ^ unit, 1_597_334_677);
  }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2_246_822_507) ^ Math.imul(h2 ^ (h2 >>> 13), 3_266_489_909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2_246_822_507) ^ Math.imul(h1 ^ (h1 >>> 13), 3_266_489_909);
  return (4_294_967_296 * (2_097_151 & h2) + (h1 >>> 0)).toString(16).padStart(14, '0');
}

export const MergePreview = z.object({
  /** the versions of Main and of the draft this was worked out on: send both with the merge */
  mainVersionId: Id,
  draftVersionId: Id,
  /**
   * the decisions this preview was worked out for, as `decisionsToken` names them: a preview
   * whose token is not that of the decisions a page holds now says nothing about them
   */
  decisions: z.string(),
  /**
   * merging with these decisions would go through as things stand: every conflict decided,
   * nothing in `blockers`, and the file the merge would write checked for these decisions.
   * Never true while that check is unknown (a conflict undecided, or `checkingMergedFile`)
   */
  ready: z.boolean(),
  mainMoved: z.boolean(),
  /**
   * a document merge's: whether edits to different sentences of one paragraph were combined (true)
   * or asked about (false) in working this out, as the workspace said; null when it plays no
   * part (a workbook, or Main has not moved). Send it with the merge. Always sent; optional
   * only so that previews made up before it still read
   */
  combineWords: z.boolean().nullable().optional(),
  /**
   * a document merge's: the paragraphs it combined from both sides' edits to different parts of
   * one paragraph, in merged-file order: where each is in the merged file (`block`, as
   * DecidedPlace.block) and its text, clipped (`clipped` on one cut). The first ENTRIES_SHOWN;
   * `combinedCount` gives how many when there are more. Absent when none was combined
   */
  combined: z
    .array(
      z.object({
        block: z.number().int().min(0),
        text: z.string(),
        clipped: z.literal(true).optional(),
      }),
    )
    .optional(),
  combinedCount: z.number().int().min(0).optional(),
  /**
   * a page of the conflicts: `CONFLICTS_PAGE` of them from `conflictsFrom`, each clipped
   * (`clipped`, shared/api/bounds.ts); the whole of one is `GET /change-requests/:id/conflicts/:conflictId`
   */
  conflicts: z.array(ShownConflict),
  conflictsFrom: z.number().int().min(0),
  /** how many conflicts in all, and how many of them the decisions asked about decide */
  conflictCount: z.number().int().min(0),
  decided: z.number().int().min(0),
  /** how many conflicts in all are still undecided */
  unresolved: z.number().int().min(0),
  /**
   * the ids among the decisions sent (`resolutions`) and `held` that are no conflict of this
   * merge: Main or the draft moved and the conflict went away. Drop them, and say so. The first
   * GONE_SHOWN of them, sent ones first, in the order sent; `goneCount` is how many in all (the
   * next preview names more, once these are dropped)
   */
  gone: z.array(z.string()),
  goneCount: z.number().int().min(0),
  /**
   * what the engine combined without asking: cells or paragraphs from each
   * side, rows or paragraphs inserted and deleted. Null when Main has not
   * moved (`mainMoved` false): merging then takes the draft as it is, and
   * nothing is combined
   */
  stats: MergeStats.nullable(),
  impact: Impact.nullable(),
  writer: WriterPlan.nullable(),
  interactions: Interactions.nullable(),
  blockers: z.array(z.string()),
  /**
   * the file the merge would write is still being written and checked: the
   * blockers say so, merging is held, and asking again finds the answer
   */
  checkingMergedFile: z.boolean(),
  approvals: z.number().int().min(0),
  required: z.number().int().min(0),
  rule: ImpactRule.nullable(),
  /**
   * what the merge would not carry, as the merge record will keep it (`notCarried`): empty when
   * Main has not moved; null while conflicts are undecided or the merged file is still being checked
   */
  notCarried: z.array(z.string()).nullable(),
  /** how many things in all, as the engine counts them, when `notCarried` is a list */
  notCarriedCount: NotCarriedCount,
  /** only when a work budget made the merge coarser than usual: what to know before merging */
  notices: z.array(z.string()).optional(),
  /**
   * checks run on Main and the file the merge would write; only when Main
   * moved and every conflict is decided (otherwise the merged file is the
   * draft's, which its own checks covered)
   */
  mergeChecks: z.array(MergeTimeCheck).optional(),
});
export type MergePreview = z.infer<typeof MergePreview>;

export const AddCommentBody = z.strictObject({
  body: z.string().trim().max(20_000).default(''),
  /** where a new thread points; replies inherit their thread's */
  anchor: CommentAnchor.nullable().optional(),
  /** the thread this replies to */
  parentId: Id.nullable().optional(),
});

/**
 * `versionId` is the draft version the reviewer looked at. A review of any
 * version but the draft's newest is refused with 409: there is a newer
 * version to look at first.
 */
export const ReviewBody = z.strictObject({
  state: z.enum(['approved', 'changes_requested']).default('approved'),
  body: z.string().trim().max(20_000).default(''),
  versionId: Id,
});

const CrParams = z.object({ id: IdParam });

export const listTimeline = endpoint({
  method: 'GET',
  path: '/change-requests/:id/timeline',
  summary: "A change request's timeline, a page at a time, newest first",
  access: 'user',
  params: CrParams,
  query: PageQuery,
  response: peoplePage(ActivityEvent),
});

/** Each thread with its first page of replies; the cursor goes back in time. */
export const listThreads = endpoint({
  method: 'GET',
  path: '/change-requests/:id/threads',
  summary: "A change request's comment threads, a page at a time, newest first",
  access: 'user',
  params: CrParams,
  query: PageQuery,
  response: peoplePage(CommentThread),
});

export const listReplies = endpoint({
  method: 'GET',
  path: '/comments/:id/replies',
  summary: 'The replies in a thread, a page at a time, oldest first',
  access: 'user',
  params: z.object({ id: IdParam }),
  query: PageQuery,
  response: peoplePage(CommentReply),
});

export const getChangeRequest = endpoint({
  method: 'GET',
  path: '/change-requests/:id',
  summary: 'A change request: reviews, checks, rules, timeline, threads and merge state',
  access: 'user',
  params: CrParams,
  response: ChangeRequestPageData,
});

/** Between two versions of the draft; the default is its starting point to its latest version. */
export const getChangeRequestDiff = endpoint({
  method: 'GET',
  path: '/change-requests/:id/diff',
  summary: 'What a change request changes',
  access: 'user',
  params: CrParams,
  query: z.object({ from: IdParam.optional(), to: IdParam.optional() }),
  response: ChangeRequestDiff,
});

/** Documents only. */
export const downloadRedline = endpoint({
  method: 'GET',
  path: '/change-requests/:id/redline',
  summary: 'A Word redline (tracked changes) of a document change request',
  access: 'user',
  params: CrParams,
  response: 'file',
});

/**
 * Comments one person may post in a while (replies included): each notifies
 * people and may call webhooks. Past it, 429 with Retry-After.
 */
export const COMMENTS_PER_PERSON = { max: 60, minutes: 10 };

/** Reviews one person may give in a while, for the same reason: each is on the timeline and notifies. */
export const REVIEWS_PER_PERSON = { max: 60, minutes: 10 };

/**
 * Single conflicts one person may ask for in a while (`getConflict`): each may work out a merge,
 * or read a decision a merge kept. Past it, 429 with Retry-After.
 */
export const CONFLICT_READS_PER_PERSON = { max: 120, minutes: 1 };

export const addComment = endpoint({
  method: 'POST',
  path: '/change-requests/:id/comments',
  summary: 'Start a comment thread, or reply to one',
  access: 'user',
  params: CrParams,
  body: AddCommentBody,
  response: CommentRecord,
});

export const resolveComment = endpoint({
  method: 'POST',
  path: '/comments/:id/resolve',
  summary: 'Resolve a comment thread, or reopen it with `resolved: false`',
  access: 'user',
  params: z.object({ id: IdParam }),
  body: z.strictObject({ resolved: z.boolean().default(true) }),
  response: Ok,
});

export const review = endpoint({
  method: 'POST',
  path: '/change-requests/:id/reviews',
  summary: 'Approve a change request, or request changes',
  access: 'user',
  params: CrParams,
  body: ReviewBody,
  response: Ok,
});

export const setReviewers = endpoint({
  method: 'PUT',
  path: '/change-requests/:id/reviewers',
  summary: 'Set who is asked to review a change request',
  access: 'user',
  params: CrParams,
  /**
   * `shownReviewers`: the list being replaced, as it was shown. If it has
   * changed since, 409 `changed_since_shown` and nothing is changed.
   */
  body: z.strictObject({
    reviewers: z.array(UserId).max(50),
    shownReviewers: z.array(UserId).max(50),
  }),
  response: Ok,
});

export const rerunChecks = endpoint({
  method: 'POST',
  path: '/change-requests/:id/rerun-checks',
  summary: "Run the built-in checks again on the draft's latest version",
  access: 'user',
  params: CrParams,
  response: Ok,
});

export const previewMerge = endpoint({
  method: 'POST',
  path: '/change-requests/:id/merge-preview',
  summary: 'What merging with these conflict decisions would do, without merging',
  access: 'user',
  params: CrParams,
  body: PreviewBody,
  entriesAtMost: { resolutions: DECISIONS_MOST },
  response: MergePreview,
});

/**
 * What the merged-file diff is asked about: the decisions, as the preview takes them (undecided
 * conflicts are Main's for now); which side to compare the merged file with, Main ('main', the
 * default: what the merge would change on Main) or the draft ('draft': what Main brings to the
 * draft); and, for a workbook, which sheet (by its name in the comparison; the default is the
 * first sheet with changes).
 */
export const MergedDiffBody = Decided.extend({
  against: z.enum(['main', 'draft']).default('main'),
  sheet: z.string().max(200).optional(),
});

/** One sheet of the merged-file comparison: its name, as the merged file has it unless removed. */
export const MergedDiffSheet = z.object({
  name: z.string(),
  status: z.enum(['added', 'removed', 'renamed', 'modified', 'unchanged']),
  /** the entries the comparison lists for this sheet */
  changes: z.number().int(),
});

/**
 * Where one decision wrote in the merged file: the cells (A1, on `sheet`) of a workbook, or the
 * paragraph or table (its index among the merged document's blocks). A single cell's decision
 * to keep Main's is listed too. Only the sheet shown carries its conflicts.
 */
export const DecidedPlace = z.object({
  conflictId: z.string(),
  sheet: z.string().optional(),
  cells: z.array(z.string()).optional(),
  block: z.number().int().optional(),
});

const MergedDiffExtra = {
  mainVersionId: Id,
  draftVersionId: Id,
  against: z.enum(['main', 'draft']),
  /** `decisionsToken` of the decisions this answer was worked out with: drop an answer that is not the page's */
  decisions: z.string(),
  /** conflicts not decided, shown as Main's for now */
  unresolved: z.number().int(),
  /** every sheet of the comparison; empty for a document */
  sheets: z.array(MergedDiffSheet),
  /** the sheet shown, which `before`, `after` and `diff` hold alone; null for a document */
  sheet: z.string().nullable(),
  /** where the decisions wrote, on the sheet shown */
  decided: z.array(DecidedPlace),
  /**
   * a document's: where in the merged file the paragraphs the merge combined from both sides'
   * edits are (as DecidedPlace.block), the first COMBINED_MARKED in merged-file order;
   * `combinedCount` says how many when there are more. Absent when none was, and for a workbook
   */
  combined: z.array(z.number().int().min(0)).optional(),
  combinedCount: z.number().int().min(0).optional(),
  /**
   * where the conflicts not decided yet are, on the sheet shown: they show Main's for now, and
   * are placed where a decision other than Main's would write
   */
  undecided: z.array(DecidedPlace),
  /**
   * conflicts of the view shown, decided or not, marked in neither list: in a workbook, past the
   * conflicts looked for (20 besides single cells), a decision that keeps Main's other than a
   * single cell's, or one found nowhere; in a document, one whose outcome is no paragraph (a
   * header, footer or note) or leaves nothing. The first UNPLACED_SHOWN; `unplacedCount` gives how many
   */
  unplaced: z.array(z.string()),
  unplacedCount: z.number().int(),
  /** key outputs on the sheet shown, in the compared side and in the merged file; null for a document */
  outputs: z.array(KeyOutputPlacement).nullable(),
  /** cells of the sheet shown the merged file holds not recalculated, as 'Sheet 1'!B4 */
  notRecalculated: z.array(z.string()),
};

/**
 * The merged file as a diff before merging, with these decisions, compared with Main or with the
 * draft. A workbook comes one sheet at a time, in the shape of a whole workbook holding that one
 * sheet (`before`, `after`, and `diff` with that sheet's entry; its counts and item lists are
 * the whole comparison's); a document comes whole. `refused` says why the merged file could
 * not be worked out or compared, in place of it.
 */
export const MergedDiff = z.discriminatedUnion('kind', [
  XlsxComparison.extend(MergedDiffExtra),
  DocxComparison.extend(MergedDiffExtra),
  z.object({
    kind: z.literal('refused'),
    fileKind: FileKind,
    refusal: Refusal,
    ...MergedDiffExtra,
  }),
]);
export type MergedDiff = z.infer<typeof MergedDiff>;

/**
 * Merged-file diffs one person may ask for in a while (`getMergedDiff`): each may work out a
 * merge and compare it. Past it, 429 with Retry-After.
 */
export const MERGED_DIFFS_PER_PERSON = { max: 60, minutes: 1 };

/**
 * 404 for a sheet the comparison does not have; 400 for a decision a conflict does not offer.
 * Writes nothing.
 */
export const getMergedDiff = endpoint({
  method: 'POST',
  path: '/change-requests/:id/merged-diff',
  summary: 'The merged file, with these conflict decisions, as a diff from Main or the draft',
  access: 'user',
  params: CrParams,
  body: MergedDiffBody,
  entriesAtMost: { resolutions: DECISIONS_MOST },
  response: MergedDiff,
});

/**
 * One conflict whole, where answers show it clipped: while the request is open, as Main and
 * the draft stand now (`state` open, with the versions it was worked out on); once merged, the
 * decision the merge kept (`state` merged). 404 when the request has no conflict with that id
 * (Main or the draft may have moved since: ask for the preview again).
 */
export const ConflictDetail = z.discriminatedUnion('state', [
  z.object({
    state: z.literal('open'),
    mainVersionId: Id,
    draftVersionId: Id,
    conflict: MergeConflict,
  }),
  z.object({ state: z.literal('merged'), decision: EvidenceConflict }),
]);
export type ConflictDetail = z.infer<typeof ConflictDetail>;

export const getConflict = endpoint({
  method: 'GET',
  path: '/change-requests/:id/conflicts/:conflictId',
  summary: 'One conflict of a merge, whole',
  access: 'user',
  params: z.object({ id: IdParam, conflictId: z.string().min(1).max(200) }),
  response: ConflictDetail,
});

/** Refused with 409 and `blockers`, `conflicts` or `residue` in the error body. */
export const merge = endpoint({
  method: 'POST',
  path: '/change-requests/:id/merge',
  summary: 'Merge a change request into Main',
  access: 'user',
  params: CrParams,
  body: MergeBody,
  entriesAtMost: { resolutions: DECISIONS_MOST },
  response: VersionView,
  idempotent: true,
});

export const closeChangeRequest = endpoint({
  method: 'POST',
  path: '/change-requests/:id/close',
  summary: 'Close a change request without merging',
  access: 'user',
  params: CrParams,
  response: Ok,
});

export const reopenChangeRequest = endpoint({
  method: 'POST',
  path: '/change-requests/:id/reopen',
  summary: 'Reopen a closed change request',
  access: 'user',
  params: CrParams,
  response: Ok,
});
