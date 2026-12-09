/**
 * Records that appear in many responses: people, workspaces, files, drafts,
 * change requests, versions and activity events. Most are database rows sent
 * as stored, so they keep their snake_case column names, and flags arrive
 * as 0 or 1 because SQLite has no booleans.
 */
import { z } from 'zod';
import { Id, Timestamp, UserId } from './common';
import { DiffCounts, FileKind, OutputImpact } from './engine';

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

/** 0 or 1. */
const Flag = z.number().int().min(0).max(1);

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
  required_approvals: z.number().int().min(0),
  require_checks: Flag,
  dismiss_stale_approvals: Flag,
  /** impact rule: a move of more than this many basis points in a percentage output... */
  impact_bps: z.number().int().nullable(),
  /** ...needs approval from this person */
  impact_approver: UserId.nullable(),
  created_at: Timestamp,
});
export type WorkspaceRecord = z.infer<typeof WorkspaceRecord>;

export const FileRecord = z.object({
  id: Id,
  workspace_id: Id,
  name: z.string(),
  kind: FileKind,
  created_by: UserId,
  created_at: Timestamp,
  main_version_id: Id,
});
export type FileRecord = z.infer<typeof FileRecord>;

export const DraftRecord = z.object({
  id: Id,
  file_id: Id,
  name: z.string(),
  created_by: UserId,
  created_at: Timestamp,
  base_version_id: Id,
  head_version_id: Id,
  status: DraftStatus,
});
export type DraftRecord = z.infer<typeof DraftRecord>;

export const ChangeRequestRecord = z.object({
  id: Id,
  /** numbered per workspace, like pull requests per repository */
  number: z.number().int().positive(),
  workspace_id: Id,
  file_id: Id,
  draft_id: Id,
  title: z.string(),
  description: z.string(),
  author_id: UserId,
  status: RequestStatus,
  created_at: Timestamp,
  updated_at: Timestamp,
  merged_at: Timestamp.nullable(),
  merged_by: UserId.nullable(),
  merge_version_id: Id.nullable(),
});
export type ChangeRequestRecord = z.infer<typeof ChangeRequestRecord>;

/** A version as the API shows it: the stored row with its content hash named `sha256`. */
export const VersionView = z.object({
  id: Id,
  file_id: Id,
  number: z.number().int().positive(),
  /** null for versions on Main */
  draft_id: Id.nullable(),
  message: z.string(),
  author_id: UserId,
  created_at: Timestamp,
  change_request_id: Id.nullable(),
  source: VersionSource,
  tag: z.string().nullable(),
  size: z.number().int().min(0),
  original_name: z.string().nullable(),
  write_mode: WriteMode.nullable(),
  locked: z.boolean(),
  locked_by: UserId.nullable(),
  locked_at: Timestamp.nullable(),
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
 * event type (`cr.merged` carries `number` and `resolutions`, `version.locked`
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
  passed: z.number().optional(),
  failed: z.number().optional(),
  total: z.number().optional(),
  tag: z.string().nullable().optional(),
  label: z.string().optional(),
  sheet: z.string().optional(),
  addr: z.string().optional(),
  text: z.string().optional(),
  matchText: z.string().optional(),
  writer: MergeWriter.optional(),
  note: z.string().nullable().optional(),
  residue: z.array(z.string()).optional(),
  confirmed: z
    .object({ fromMain: z.number(), fromDraft: z.number(), decisions: z.number() })
    .optional(),
  mainMoved: z.boolean().optional(),
  conflictsResolved: z.number().optional(),
  resolutions: z.array(ResolvedConflict).optional(),
});
export type EventData = z.infer<typeof EventData>;

export const ActivityEvent = z.object({
  id: Id,
  workspace_id: Id.nullable(),
  file_id: Id.nullable(),
  cr_id: Id.nullable(),
  type: z.string(),
  actor_id: UserId.nullable(),
  data: EventData,
  created_at: Timestamp,
});
export type ActivityEvent = z.infer<typeof ActivityEvent>;

/** What changed between two versions, as stored for lists (counts are null when nothing did). */
export const DiffSummary = z.object({
  kind: FileKind,
  counts: DiffCounts.nullable(),
  summary: z.string(),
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
