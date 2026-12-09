/**
 * Versions: viewing one, downloading it (stamped with where it came from),
 * comparing two, naming and locking versions of Main, and what changed on
 * Main since a given version.
 */
import { z } from 'zod';
import { Id, IdParam, Ok, QueryFlag, Timestamp, UserId } from './common';
import { endpoint } from './endpoint';
import { DocDiff, DocModel, WorkbookDiff, WorkbookModel } from './engine';
import { Impact, UsersById, VersionView } from './records';

export const VersionModel = z.discriminatedUnion('kind', [
  z.object({ kind: z.literal('xlsx'), version: VersionView, model: WorkbookModel }),
  z.object({ kind: z.literal('docx'), version: VersionView, model: DocModel }),
]);
export type VersionModel = z.infer<typeof VersionModel>;

export const XlsxComparison = z.object({
  kind: z.literal('xlsx'),
  diff: WorkbookDiff,
  before: WorkbookModel,
  after: WorkbookModel,
});
export const DocxComparison = z.object({
  kind: z.literal('docx'),
  diff: DocDiff,
  before: DocModel,
  after: DocModel,
});

/** A diff together with the two models it compares, told apart by file kind. */
export const Comparison = z.discriminatedUnion('kind', [XlsxComparison, DocxComparison]);
export type Comparison = z.infer<typeof Comparison>;

/** A change request merged into Main after a given version. */
export const MergedSince = z.object({
  id: Id,
  number: z.number().int().positive(),
  title: z.string(),
  authorId: UserId,
  versionNumber: z.number().int().positive(),
  mergedAt: Timestamp,
  mergedBy: UserId,
});
export type MergedSince = z.infer<typeof MergedSince>;

export const SinceData = z.object({
  from: VersionView,
  to: VersionView,
  diff: z.union([WorkbookDiff, DocDiff]),
  before: z.union([WorkbookModel, DocModel]),
  after: z.union([WorkbookModel, DocModel]),
  crs: z.array(MergedSince),
  impact: Impact.nullable(),
  users: UsersById,
});
export type SinceData = z.infer<typeof SinceData>;

const VersionParams = z.object({ id: IdParam });

export const viewVersion = endpoint({
  method: 'GET',
  path: '/versions/:id/view',
  summary: 'The parsed contents of a version',
  access: 'user',
  params: VersionParams,
  response: VersionModel,
});

/**
 * The file of a version, stamped with the version it came from so that an
 * edited copy can be placed when it comes back. `?raw=1` sends the stored
 * bytes unstamped.
 */
export const downloadVersion = endpoint({
  method: 'GET',
  path: '/versions/:id/download',
  summary: 'Download the file of a version',
  access: 'user',
  params: VersionParams,
  query: z.object({ raw: QueryFlag }),
  response: 'file',
});

/** The diff alone; the models are what viewVersion returns for each. */
export const compareVersions = endpoint({
  method: 'GET',
  path: '/versions/:a/compare/:b',
  summary: 'Compare two versions of a file',
  access: 'user',
  params: z.object({ a: IdParam, b: IdParam }),
  response: z.union([WorkbookDiff, DocDiff]),
});

/** Locking names the version too; a locked version cannot be renamed. */
export const lockVersion = endpoint({
  method: 'POST',
  path: '/versions/:id/lock',
  summary: 'Lock a version of Main under a name',
  access: 'user',
  params: VersionParams,
  body: z.strictObject({ name: z.string().trim().max(100).default('') }),
  response: VersionView,
});

/** An empty tag removes it. */
export const tagVersion = endpoint({
  method: 'POST',
  path: '/versions/:id/tag',
  summary: 'Name a version of Main',
  access: 'user',
  params: VersionParams,
  body: z.strictObject({ tag: z.string().trim().max(100).default('') }),
  response: Ok,
});

export const changesSince = endpoint({
  method: 'GET',
  path: '/files/:id/since/:vid',
  summary: 'What changed on Main since a version',
  access: 'user',
  params: z.object({ id: IdParam, vid: IdParam }),
  response: SinceData,
});
