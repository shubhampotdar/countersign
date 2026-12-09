/**
 * Drafts: the draft page, adding versions (an upload or edits made in the
 * browser), closing a draft, and opening a change request from it.
 */
import { z } from 'zod';
import { IdParam, Ok, UserId } from './common';
import { endpoint } from './endpoint';
import { DiffCounts } from './engine';
import {
  ChangeRequestRecord,
  DraftRecord,
  FileRecord,
  Impact,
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
  draft: DraftRecord,
  file: FileRecord,
  workspace: WorkspaceRecord,
  /** the draft's versions, newest first */
  versions: z.array(VersionView),
  base: VersionView,
  head: VersionView,
  cr: ChangeRequestRecord.nullable(),
  summary: z.string(),
  counts: DiffCounts.nullable(),
  impact: Impact.nullable(),
  /** Main has new versions since the draft started */
  mainMoved: z.boolean(),
  mainVersion: VersionView,
  users: UsersById,
});
export type DraftPageData = z.infer<typeof DraftPageData>;

const SheetName = z.string().min(1).max(200);
const Row = z.number().int().positive();

/** An edit from the in-browser workbook editor: a cell's new input (a value or a formula), or a row. */
export const CellEdit = z.discriminatedUnion('kind', [
  z.object({
    kind: z.literal('set'),
    sheet: SheetName,
    addr: z.string().min(1).max(20),
    input: z.string().max(MAX_CELL_INPUT),
  }),
  z.object({ kind: z.literal('insertRow'), sheet: SheetName, row: Row }),
  z.object({ kind: z.literal('deleteRow'), sheet: SheetName, row: Row }),
]);
export type CellEdit = z.infer<typeof CellEdit>;

/** An edit from the in-browser document editor: a paragraph's new text, or one inserted or deleted. */
export const ParagraphEdit = z.object({
  /** 0-based */
  index: z.number().int().min(0),
  text: z.string().max(MAX_PARAGRAPH).default(''),
  /** replace (the default), insert a new paragraph after `index`, or delete it */
  op: z.enum(['replace', 'insertAfter', 'delete']).optional(),
});
export type ParagraphEdit = z.infer<typeof ParagraphEdit>;

const Message = z.string().trim().max(500).default('');

export const OpenChangeRequestBody = z.object({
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

export const uploadDraftVersion = endpoint({
  method: 'POST',
  path: '/drafts/:id/versions',
  summary: 'Add an uploaded file to a draft as its next version',
  access: 'user',
  params: DraftParams,
  files: ['file'],
  body: z.object({ message: Message }),
  response: VersionView,
});

export const editWorkbookDraft = endpoint({
  method: 'POST',
  path: '/drafts/:id/edits',
  summary: "Save edits to a workbook draft's latest version as a new version",
  access: 'user',
  params: DraftParams,
  body: z.object({ edits: z.array(CellEdit).max(MAX_EDITS).default([]), message: Message }),
  response: VersionView,
});

export const editDocumentDraft = endpoint({
  method: 'POST',
  path: '/drafts/:id/doc-edits',
  summary: "Save edits to a document draft's latest version as a new version",
  access: 'user',
  params: DraftParams,
  body: z.object({ blocks: z.array(ParagraphEdit).max(MAX_EDITS).default([]), message: Message }),
  response: VersionView,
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
