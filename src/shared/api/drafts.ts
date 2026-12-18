/**
 * Drafts: the draft page, adding versions (an upload or edits made in the
 * browser), closing a draft, and opening a change request from it.
 */
import { z } from 'zod';
import { Id, IdParam, NextCursor, Ok, PageQuery, UserId } from './common';
import { endpoint } from './endpoint';
import { WorkspaceAccess } from './members';
import {
  CellAddress,
  DiffCounts,
  MergeConflict,
  ParagraphIndex,
  RowNumber,
  SheetName,
  ShownConflict,
} from './engine';
import { DECISIONS_MOST, Resolutions } from './change-requests';
import {
  ChangeRequestRecord,
  DraftRecord,
  FileRecord,
  Impact,
  Refusal,
  peoplePage,
  UsersById,
  VersionView,
  WorkspaceRecord,
} from './records';

/** Most edits one save may carry. */
const MAX_EDITS = 10_000;
/** The most text a cell can hold in Excel. */
const MAX_CELL_INPUT = 32_767;
/** A generous bound on one paragraph. */
const MAX_PARAGRAPH = 100_000;

export const DraftPageData = z.object({
  /** your role here and what it allows (members.ts) */
  access: WorkspaceAccess,
  draft: DraftRecord,
  file: FileRecord,
  workspace: WorkspaceRecord,
  /** the draft's versions, newest first: the first page (`EMBEDDED_PAGE_SIZE`) */
  versions: z.array(VersionView),
  /** the rest: `GET /drafts/:id/versions?cursor=` */
  versionsNextCursor: NextCursor,
  base: VersionView,
  head: VersionView,
  cr: ChangeRequestRecord.nullable(),
  summary: z.string(),
  counts: DiffCounts.nullable(),
  /** set when the draft could not be compared with its starting point: `summary` is its message, `counts` null */
  changesRefusal: Refusal.nullable(),
  /** null when there are no key outputs, or when the draft's changes could not be worked out */
  impact: Impact.nullable(),
  /** Main has new versions since the draft started */
  mainMoved: z.boolean(),
  mainVersion: VersionView,
  users: UsersById,
});
export type DraftPageData = z.infer<typeof DraftPageData>;

/** An edit from the in-browser workbook editor: a cell's new input (a value or a formula), or a row. */
export const CellEdit = z.discriminatedUnion('kind', [
  z.strictObject({
    kind: z.literal('set'),
    sheet: SheetName,
    addr: CellAddress,
    input: z.string().max(MAX_CELL_INPUT),
  }),
  z.strictObject({ kind: z.literal('insertRow'), sheet: SheetName, row: RowNumber }),
  z.strictObject({ kind: z.literal('deleteRow'), sheet: SheetName, row: RowNumber }),
]);
export type CellEdit = z.infer<typeof CellEdit>;

/** An edit from the in-browser document editor: a paragraph's new text, or one inserted or deleted. */
export const ParagraphEdit = z.strictObject({
  index: ParagraphIndex,
  text: z.string().max(MAX_PARAGRAPH).default(''),
  /** replace (the default), insert a new paragraph after `index`, or delete it */
  op: z.enum(['replace', 'insertAfter', 'delete']).optional(),
});
export type ParagraphEdit = z.infer<typeof ParagraphEdit>;

const Message = z.string().trim().max(500).default('');

export const OpenChangeRequestBody = z.strictObject({
  title: z.string().trim().max(200).default(''),
  description: z.string().trim().max(20_000).default(''),
  reviewers: z.array(UserId).max(50).default([]),
});
export type OpenChangeRequestBody = z.infer<typeof OpenChangeRequestBody>;

const DraftParams = z.object({ id: IdParam });

export const getDraft = endpoint({
  method: 'GET',
  path: '/drafts/:id',
  summary: "A draft's versions, what it changes, and its change request",
  access: 'user',
  params: DraftParams,
  response: DraftPageData,
});

export const listDraftVersions = endpoint({
  method: 'GET',
  path: '/drafts/:id/versions',
  summary: "A draft's versions, a page at a time, newest first",
  access: 'user',
  params: DraftParams,
  query: PageQuery,
  response: peoplePage(VersionView),
});

/**
 * Adding a version names the draft's newest version when the person started
 * (`headVersionId`). If another version arrived since, the answer is 409 and
 * nothing is saved, so one person's work never silently replaces another's.
 */
export const uploadDraftVersion = endpoint({
  method: 'POST',
  path: '/drafts/:id/versions',
  summary: 'Add an uploaded file to a draft as its next version',
  access: 'user',
  params: DraftParams,
  files: ['file'],
  body: z.strictObject({ message: Message, headVersionId: IdParam }),
  response: VersionView,
  idempotent: true,
});

export const editWorkbookDraft = endpoint({
  method: 'POST',
  path: '/drafts/:id/edits',
  summary: "Save edits to a workbook draft's latest version as a new version",
  access: 'user',
  params: DraftParams,
  body: z.strictObject({
    edits: z.array(CellEdit).max(MAX_EDITS).default([]),
    message: Message,
    headVersionId: Id,
  }),
  response: VersionView,
  idempotent: true,
});

export const editDocumentDraft = endpoint({
  method: 'POST',
  path: '/drafts/:id/doc-edits',
  summary: "Save edits to a document draft's latest version as a new version",
  access: 'user',
  params: DraftParams,
  body: z.strictObject({
    blocks: z.array(ParagraphEdit).max(MAX_EDITS).default([]),
    message: Message,
    headVersionId: Id,
  }),
  response: VersionView,
  idempotent: true,
});

/**
 * Edits made on one version of a draft (`editedOn`), put on its newest (`onto`, "version N"):
 * a three-way merge with `editedOn` as the base, version N on one side (option key `main`,
 * "Use draft version N’s") and the edits on the other (`branch`, "Keep yours"), so rows and
 * paragraphs pair as a change request's merge pairs them. `edits` for a workbook, `blocks` for
 * a document, as `/edits` and `/doc-edits` take them. `resolutions` decides its conflicts, as a
 * merge preview's do.
 */
const RebaseBody = z.strictObject({
  editedOn: Id,
  onto: Id,
  edits: z.array(CellEdit).max(MAX_EDITS).default([]),
  blocks: z.array(ParagraphEdit).max(MAX_EDITS).default([]),
  resolutions: Resolutions.default({}),
});

export const RebasePreviewBody = RebaseBody.extend({
  conflictsFrom: z.number().int().min(0).max(1_000_000).default(0),
});

export const RebasePreview = z.object({
  editedOn: Id,
  onto: Id,
  /** the decisions this was worked out for, as `decisionsToken` names them */
  decisions: z.string(),
  /** every conflict decided: the save would go through as things stand (unless its file fails its check) */
  clean: z.boolean(),
  /** a page of the conflicts, CONFLICTS_PAGE from `conflictsFrom`, each clipped as a merge preview's */
  conflicts: z.array(ShownConflict),
  conflictsFrom: z.number().int().min(0),
  conflictCount: z.number().int().min(0),
  decided: z.number().int().min(0),
  unresolved: z.number().int().min(0),
  /** ids among `resolutions` that are no conflict here, the first GONE_SHOWN; `goneCount` how many */
  gone: z.array(z.string()),
  goneCount: z.number().int().min(0),
  /** what the merge could not do exactly, clipped */
  notices: z.array(z.string()),
});
export type RebasePreview = z.infer<typeof RebasePreview>;

/**
 * Versions one person may save in a while (workbook and document edits, uploads to a draft,
 * rebases): each costs engine work. Someone saving as fast as they click, through two tabs and
 * their stale-save retries, saved 23 in a minute. Past it, 429 with Retry-After.
 */
export const EDITS_PER_PERSON = { max: 60, minutes: 1 };

/**
 * Rebase previews one person may ask for in a while: each works out edits and a merge, and
 * stores nothing. Past it, 429 with Retry-After. A rebase that saves counts as a version saved.
 */
export const REBASE_PREVIEWS_PER_PERSON = { max: 120, minutes: 1 };

export const previewRebase = endpoint({
  method: 'POST',
  path: '/drafts/:id/rebase-preview',
  summary:
    'What putting edits made on one version of a draft on its newest would do, without saving',
  access: 'user',
  params: DraftParams,
  body: RebasePreviewBody,
  entriesAtMost: { resolutions: DECISIONS_MOST },
  response: RebasePreview,
});

/**
 * The same merge, written, checked as a merge's file is, and saved as the draft's next version.
 * 409 `head_moved` when `onto` is no longer the newest, `unresolved_conflicts` while a conflict
 * is undecided, `self_check_failed` when the file it would write fails its check: nothing is
 * saved. When `editedOn` is `onto`, a plain save of the edits.
 */
export const rebaseDraft = endpoint({
  method: 'POST',
  path: '/drafts/:id/rebase',
  summary: 'Put edits made on one version of a draft on its newest, as its next version',
  access: 'user',
  params: DraftParams,
  body: RebaseBody.extend({ message: Message }),
  entriesAtMost: { resolutions: DECISIONS_MOST },
  response: VersionView,
  idempotent: true,
});

/**
 * One conflict of a rebase whole, where the preview shows it clipped: the rebase is sent as for
 * the preview, with the conflict's id. 404 when it has no conflict with that id (the draft may
 * have moved since: ask for the preview again). Counts as a rebase preview; saves nothing.
 */
export const getRebaseConflict = endpoint({
  method: 'POST',
  path: '/drafts/:id/rebase-conflict',
  summary: 'One conflict of putting edits on the newest version of a draft, whole',
  access: 'user',
  params: DraftParams,
  body: RebaseBody.extend({ conflictId: z.string().max(200) }),
  entriesAtMost: { resolutions: DECISIONS_MOST },
  response: z.object({ editedOn: Id, onto: Id, conflict: MergeConflict }),
});

export const closeDraft = endpoint({
  method: 'POST',
  path: '/drafts/:id/close',
  summary: 'Discard a draft',
  access: 'user',
  params: DraftParams,
  response: Ok,
});

export const openChangeRequest = endpoint({
  method: 'POST',
  path: '/drafts/:id/change-request',
  summary: 'Open a change request for a draft',
  access: 'user',
  params: DraftParams,
  body: OpenChangeRequestBody,
  response: ChangeRequestRecord,
});
