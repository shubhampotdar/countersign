/**
 * A file: its page (Main's history, drafts, activity, key outputs), who last
 * changed a cell or paragraph, key outputs, placing a returned copy, and
 * starting a draft.
 */
import { z } from 'zod';
import type { OutputImpact as OutputImpactType } from '../../engine/browser';
import { Id, IdParam, NextCursor, Ok, PageQuery, Timestamp, UserId } from './common';
import { endpoint } from './endpoint';
import { WorkspaceAccess } from './members';
import {
  ColumnNumber,
  ColumnParam,
  OutputReading,
  ParagraphIndex,
  RowNumber,
  RowParam,
  SheetName,
} from './engine';
import {
  ActivityEvent,
  DiffSummary,
  DraftRecord,
  DraftStatus,
  FileRecord,
  Refusal,
  RequestStatus,
  User,
  peoplePage,
  UsersById,
  VersionView,
  WorkspaceRecord,
} from './records';

export const FileHistoryVersion = VersionView.extend({
  /** the change request whose merge produced this version */
  cr: z
    .object({ id: Id, number: z.number().int(), title: z.string(), authorId: UserId })
    .nullable(),
  /** what this version changed compared with the one before it */
  changes: DiffSummary.nullable(),
});
export type FileHistoryVersion = z.infer<typeof FileHistoryVersion>;

export const FileDraft = DraftRecord.extend({
  head: VersionView,
  base: VersionView,
  /** number of versions in the draft */
  versions: z.number().int().min(0),
  /** the draft's latest change request, if it has one */
  cr: z
    .object({ id: Id, number: z.number().int(), title: z.string(), status: RequestStatus })
    .optional(),
});
export type FileDraft = z.infer<typeof FileDraft>;

export const KeyOutputValue = z.object({
  id: Id,
  label: z.string(),
  kind: z.custom<OutputImpactType['kind']>((value) => typeof value === 'string'),
  reading: OutputReading.nullable(),
});
export type KeyOutputValue = z.infer<typeof KeyOutputValue>;

export const FilePageData = z.object({
  /** your role here and what it allows (members.ts) */
  access: WorkspaceAccess,
  file: FileRecord,
  workspace: WorkspaceRecord,
  main: VersionView,
  /** versions on Main, newest first: the first page (`EMBEDDED_PAGE_SIZE`) */
  versions: z.array(FileHistoryVersion),
  /** the rest: `GET /files/:id/versions?cursor=` */
  versionsNextCursor: NextCursor,
  /** newest first: the first page */
  drafts: z.array(FileDraft),
  /** the rest: `GET /files/:id/drafts?cursor=` */
  draftsNextCursor: NextCursor,
  activity: z.array(ActivityEvent),
  keyOutputs: z.array(KeyOutputValue),
  /** set when Main could not be read for its key outputs (a limit lowered below it, work that stopped): `keyOutputs` is then empty */
  keyOutputsRefusal: Refusal.nullable(),
  /** whole counts, for what the page shows as numbers */
  totals: z.object({
    versions: z.number().int().min(0),
    drafts: z.number().int().min(0),
    activeDrafts: z.number().int().min(0),
  }),
  /** asked to review every change request opened on this file (D21) */
  defaultReviewers: z.array(UserId),
  users: UsersById,
});
export type FilePageData = z.infer<typeof FilePageData>;

/** Who last changed a cell or paragraph on Main. */
export const Blame = z.object({
  version: z.object({
    id: Id,
    number: z.number().int(),
    createdAt: Timestamp,
    message: z.string(),
  }),
  cr: z.object({ id: Id, number: z.number().int(), title: z.string() }).nullable(),
  author: User,
});
export type Blame = z.infer<typeof Blame>;

/** A cell of a workbook whose value matters, followed through every change. */
export const KeyOutputRecord = z.object({
  id: Id,
  fileId: Id,
  label: z.string(),
  sheet: z.string(),
  r: z.number().int(),
  c: z.number().int(),
  /** the version whose coordinates sheet, r and c refer to */
  versionId: Id,
  position: z.number().int(),
  createdBy: UserId,
  createdAt: Timestamp,
});
export type KeyOutputRecord = z.infer<typeof KeyOutputRecord>;

export const AddKeyOutputBody = z.strictObject({
  sheet: SheetName,
  r: RowNumber,
  c: ColumnNumber,
  label: z.string().trim().max(100).default(''),
});

/** Which version a returned copy was based on. */
export const PlacedCopy = z.object({
  /**
   * to make the copy a draft next: works once, for you, on this file, for an
   * hour (`COPY_TOKEN_MINUTES`)
   */
  token: z.string(),
  how: z.enum(['stamp', 'guess']),
  /** share of matching content, for a guess */
  similarity: z.number().nullable(),
  stamp: z
    .object({
      downloadedAt: Timestamp,
      /** the name of who downloaded it */
      downloadedBy: z.string().nullable(),
      /**
       * this installation signed the stamp and nobody has changed it since; false for a stamp
       * edited by hand or made before stamps were signed, which is still used but cannot be trusted
       */
      verified: z.boolean(),
    })
    .nullable(),
  /** a stamp from another file, ignored */
  foreignStamp: z.object({ fileName: z.string(), label: z.string() }).nullable(),
  version: z.object({
    id: Id,
    number: z.number().int(),
    draftId: Id.nullable(),
    tag: z.string().nullable(),
    locked: z.boolean(),
    createdAt: Timestamp,
    label: z.string(),
  }),
  draft: z.object({ id: Id, name: z.string(), status: DraftStatus, baseVersionId: Id }).nullable(),
  isCurrentMain: z.boolean(),
  mainNumber: z.number().int(),
  summary: z.string(),
  unchanged: z.boolean(),
  suggestion: z.enum(['new-draft', 'add-to-draft', 'new-draft-from-base']),
  originalName: z.string(),
});
export type PlacedCopy = z.infer<typeof PlacedCopy>;

/** How long a placed copy's token works. */
export const COPY_TOKEN_MINUTES = 60;

export const DraftFromCopyBody = z.strictObject({
  /** `token` from placing the copy */
  token: z
    .string()
    .regex(/^[A-Za-z0-9_-]{43}$/, 'must be the token returned when the copy was placed'),
  versionId: Id,
  name: z.string().trim().max(100).default(''),
  message: z.string().trim().max(500).default(''),
  originalName: z.string().max(255).default('returned copy'),
});

const FileParams = z.object({ id: IdParam });

export const listFileVersions = endpoint({
  method: 'GET',
  path: '/files/:id/versions',
  summary: "A file's versions on Main, a page at a time, newest first",
  access: 'user',
  params: FileParams,
  query: PageQuery,
  response: peoplePage(FileHistoryVersion),
});

export const listFileDrafts = endpoint({
  method: 'GET',
  path: '/files/:id/drafts',
  summary: "A file's drafts, a page at a time, newest first",
  access: 'user',
  params: FileParams,
  query: PageQuery,
  response: peoplePage(FileDraft),
});

export const getFile = endpoint({
  method: 'GET',
  path: '/files/:id',
  summary: "A file's history on Main, drafts, activity and key outputs",
  access: 'user',
  params: FileParams,
  response: FilePageData,
});

/** Workbooks name a cell with sheet, r and c; documents a paragraph with block (0-based). */
export const blame = endpoint({
  method: 'GET',
  path: '/files/:id/blame',
  summary: 'Who last changed a cell or paragraph on Main',
  access: 'user',
  params: FileParams,
  query: z.object({
    sheet: z.string().max(200).optional(),
    r: RowParam.optional(),
    c: ColumnParam.optional(),
    block: z
      .string()
      .regex(/^\d{1,9}$/, 'must be a whole number')
      .transform(Number)
      .pipe(ParagraphIndex)
      .optional(),
  }),
  // null when it cannot be told
  response: Blame.nullable(),
});

export const MAX_DEFAULT_REVIEWERS = 10;

/**
 * Each must be a member who may review. The author of a change request is
 * left out of its reviewers.
 */
export const setDefaultReviewers = endpoint({
  method: 'PUT',
  path: '/files/:id/default-reviewers',
  summary: 'Choose who is asked to review every change request on a file',
  // a review rule: a session only (D7)
  access: 'session',
  params: FileParams,
  /**
   * `shownReviewers`: the list being replaced, as it was shown. If it has
   * changed since, 409 `changed_since_shown` and nothing is changed.
   */
  body: z.strictObject({
    reviewers: z.array(UserId).max(MAX_DEFAULT_REVIEWERS),
    shownReviewers: z.array(UserId).max(MAX_DEFAULT_REVIEWERS),
  }),
  response: z.object({ reviewers: z.array(UserId) }),
});

export const addKeyOutput = endpoint({
  method: 'POST',
  path: '/files/:id/key-outputs',
  summary: 'Follow a cell of a workbook as a key output',
  // key outputs decide which approvals the impact rule asks for: a rule, so a session only (D7)
  access: 'session',
  params: FileParams,
  body: AddKeyOutputBody,
  response: KeyOutputRecord,
});

export const removeKeyOutput = endpoint({
  method: 'DELETE',
  path: '/key-outputs/:id',
  summary: 'Stop following a key output',
  // key outputs decide which approvals the impact rule asks for: a rule, so a session only (D7)
  access: 'session',
  params: z.object({ id: IdParam }),
  response: Ok,
});

/** As many row keys as a workbook may have sheets kept (COUNTERSIGN_LIMIT_SHEETS' default). */
export const MAX_ROW_KEYS = 500;

/**
 * "Match rows by…" (R3): the column whose values say which row of a sheet is which (an invoice
 * number, a property id), so a comparison matches rows by it rather than by their content.
 */
export const RowKey = z.object({
  /** the sheet as it was named when the key was set; matched in any letters, as Excel does */
  sheet: z.string(),
  /** 1-based: column A is 1 */
  column: z.number().int(),
});
export type RowKey = z.infer<typeof RowKey>;

/** Row keys as one string, in any letters and order: '' for none. */
export function rowKeysId(keys: readonly RowKey[] | undefined): string {
  if (!keys?.length) return '';
  return keys
    .map((k) => `${k.sheet.toLowerCase()}\t${k.column}`)
    .toSorted()
    .join('\n');
}

/** A file's row keys, one per sheet, in the order of the sheets' names. */
export const RowKeys = z.object({ rowKeys: z.array(RowKey) });
export type RowKeys = z.infer<typeof RowKeys>;

export const getRowKeys = endpoint({
  method: 'GET',
  path: '/files/:id/row-keys',
  summary: 'The columns rows are matched by when versions of a workbook are compared',
  access: 'user',
  params: FileParams,
  response: RowKeys,
});

/**
 * One sheet's key: set, changed, or with `column: null` cleared; the other sheets' keys stay.
 * A sheet is not checked against the workbook, as it may be in an earlier version only; a key a
 * comparison cannot use is said with that comparison. A workbook only (400 otherwise); at most
 * MAX_ROW_KEYS sheets. Owners and editors; audited, and on the file's activity (`file.row_key`: sheet,
 * column, previousColumn).
 */
export const setRowKey = endpoint({
  method: 'PUT',
  path: '/files/:id/row-keys',
  summary: 'Choose the column the rows of a sheet are matched by, or clear it',
  access: 'user',
  params: FileParams,
  body: z.strictObject({
    // a sheet name Excel allows: 1 to 31 characters, none of : \ / ? * [ ]
    sheet: z
      .string()
      .min(1)
      .max(31)
      .regex(/^[^:\\/?*[\]]+$/, 'A sheet name cannot contain : \\ / ? * [ or ].'),
    column: ColumnNumber.nullable(),
  }),
  response: RowKeys,
});

/** Read by its stamp when it has one, otherwise by the closest content. Stores the upload. */
export const placeCopy = endpoint({
  method: 'POST',
  path: '/files/:id/place',
  summary: 'Find which version a returned copy was based on',
  access: 'user',
  params: FileParams,
  files: ['file'],
  response: PlacedCopy,
});

export const draftFromCopy = endpoint({
  method: 'POST',
  path: '/files/:id/place/draft',
  summary: 'Start a draft from a placed copy',
  access: 'user',
  params: FileParams,
  body: DraftFromCopyBody,
  response: z.object({ draft: DraftRecord, version: VersionView }),
  idempotent: true,
});

export const startDraft = endpoint({
  method: 'POST',
  path: '/files/:id/drafts',
  summary: "Start a draft from Main's latest version",
  access: 'user',
  params: FileParams,
  body: z.strictObject({ name: z.string().trim().max(100).default('') }),
  response: DraftRecord,
});
