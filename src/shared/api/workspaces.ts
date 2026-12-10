/**
 * The app shell (people, workspaces and the home page's examples),
 * comparing two files without storing them, and a workspace: its page, its
 * merge rules, and adding a file to it.
 */
import { z } from 'zod';
import type { KindKey } from '../kinds';
import { Id, IdParam, NextCursor, page, PageQuery, UserId } from './common';
import { endpoint } from './endpoint';
import { WorkspaceAccess, WorkspaceRole } from './members';
import { FileKind } from './engine';
import {
  ActivityEvent,
  ChangeRequestRecord,
  DiffSummary,
  FileRecord,
  RequestStatus,
  User,
  UsersById,
  VersionView,
  WorkspaceRecord,
} from './records';
import { DocxComparison, XlsxComparison } from './versions';

export const WorkspaceSummary = WorkspaceRecord.extend({
  files: z.number().int().min(0),
  openRequests: z.number().int().min(0),
  /** your role in it */
  role: WorkspaceRole,
});
export type WorkspaceSummary = z.infer<typeof WorkspaceSummary>;

/** The change request that best shows one kind of change, for the home page index. */
export const KindExample = z.object({
  kind: z.custom<KindKey>((value) => typeof value === 'string'),
  crId: Id,
  number: z.number().int().positive(),
  title: z.string(),
  status: RequestStatus,
  workspaceId: Id,
  n: z.number().int().positive(),
});
export type KindExample = z.infer<typeof KindExample>;

export const Bootstrap = z.object({
  app: z.string(),
  users: z.array(User),
  /** the workspaces you are a member of, oldest first: the first page (`EMBEDDED_PAGE_SIZE`) */
  workspaces: z.array(WorkspaceSummary),
  /** the rest: `GET /workspaces?cursor=` */
  workspacesNextCursor: NextCursor,
  /** where files are kept, in words; to be replaced by the instance information */
  storage: z.string(),
  /** where checks run, in words; to be replaced by the instance information */
  runner: z.string(),
  examples: z.array(KindExample),
});
export type Bootstrap = z.infer<typeof Bootstrap>;

const CompareExtra = {
  names: z.object({ a: z.string(), b: z.string() }),
  sizes: z.object({ a: z.number().int(), b: z.number().int() }),
  /** how long reading and comparing took */
  ms: z.number().min(0),
};
export const CompareResult = z.discriminatedUnion('kind', [
  XlsxComparison.extend(CompareExtra),
  DocxComparison.extend(CompareExtra),
]);
export type CompareResult = z.infer<typeof CompareResult>;

export const WorkspaceFile = FileRecord.extend({
  main: VersionView,
  openRequests: z.number().int().min(0),
  activeDrafts: z.number().int().min(0),
});
export type WorkspaceFile = z.infer<typeof WorkspaceFile>;

export const ChangeRequestSummary = ChangeRequestRecord.extend({
  file: z.object({ id: Id, name: z.string(), kind: FileKind }),
  draftName: z.string(),
  approvals: z.number().int().min(0),
  required: z.number().int().min(0),
  /** nothing blocks the merge (the impact rule is not checked in lists) */
  ready: z.boolean(),
  comments: z.number().int().min(0),
  checks: z.object({
    total: z.number().int().min(0),
    failed: z.number().int().min(0),
    /** checks that could not run on this file (D14) */
    notRun: z.number().int().min(0),
  }),
  reviewers: z.array(UserId),
  diff: DiffSummary,
});
export type ChangeRequestSummary = z.infer<typeof ChangeRequestSummary>;

export const WorkspacePageData = z.object({
  /** your role here and what it allows (members.ts) */
  access: WorkspaceAccess,
  workspace: WorkspaceRecord,
  /** oldest first: the first page (`EMBEDDED_PAGE_SIZE`) */
  files: z.array(WorkspaceFile),
  /** the rest: `GET /workspaces/:id/files?cursor=` */
  filesNextCursor: NextCursor,
  /** newest first: the first page */
  requests: z.array(ChangeRequestSummary),
  /** the rest: `GET /workspaces/:id/change-requests?cursor=` */
  requestsNextCursor: NextCursor,
  /** the latest events, newest first */
  activity: z.array(ActivityEvent),
  users: UsersById,
});
export type WorkspacePageData = z.infer<typeof WorkspacePageData>;

export const MIN_REQUIRED_APPROVALS = 1;
export const MAX_REQUIRED_APPROVALS = 4;

/** Fields left out keep their value. */
export const WorkspaceSettingsBody = z.strictObject({
  requiredApprovals: z
    .number()
    .int()
    .min(MIN_REQUIRED_APPROVALS)
    .max(MAX_REQUIRED_APPROVALS)
    .optional(),
  requireChecks: z.boolean().optional(),
  dismissStaleApprovals: z.boolean().optional(),
  /** a move of more than this many basis points in a percentage key output needs `impactApprover`; null or 0 turns the rule off */
  impactBps: z.number().int().min(0).max(1_000_000).nullable().optional(),
  impactApprover: UserId.nullable().optional(),
  /** only owners may merge, not editors */
  onlyOwnersMerge: z.boolean().optional(),
});
export type WorkspaceSettingsBody = z.infer<typeof WorkspaceSettingsBody>;

const WorkspaceParams = z.object({ id: IdParam });

export const MAX_WORKSPACE_NAME = 80;
export const MAX_WORKSPACE_DESCRIPTION = 500;

export const CreateWorkspaceBody = z.strictObject({
  name: z.string().trim().min(1).max(MAX_WORKSPACE_NAME),
  description: z.string().trim().max(MAX_WORKSPACE_DESCRIPTION).default(''),
});
export type CreateWorkspaceBody = z.infer<typeof CreateWorkspaceBody>;

/**
 * The person creating it becomes its owner, and it starts with the default
 * merge rules: one approval, checks required, approvals dismissed when the
 * draft changes. Needs a session (D7).
 */
export const createWorkspace = endpoint({
  method: 'POST',
  path: '/workspaces',
  summary: 'Create a workspace, with you as its owner',
  access: 'session',
  body: CreateWorkspaceBody,
  response: WorkspaceRecord,
});

export const getBootstrap = endpoint({
  method: 'GET',
  path: '/bootstrap',
  summary: 'People, workspaces and examples for the app shell',
  access: 'user',
  response: Bootstrap,
});

/** Nothing is stored. */
export const compareFiles = endpoint({
  method: 'POST',
  path: '/compare',
  summary: 'Compare two uploaded files',
  access: 'user',
  files: ['a', 'b'],
  response: CompareResult,
});

export const listWorkspaces = endpoint({
  method: 'GET',
  path: '/workspaces',
  summary: 'The workspaces you are a member of, a page at a time, oldest first',
  access: 'user',
  query: PageQuery,
  response: page(WorkspaceSummary),
});

export const listWorkspaceFiles = endpoint({
  method: 'GET',
  path: '/workspaces/:id/files',
  summary: "A workspace's files, a page at a time, oldest first",
  access: 'user',
  params: WorkspaceParams,
  query: PageQuery,
  response: page(WorkspaceFile),
});

export const listWorkspaceChangeRequests = endpoint({
  method: 'GET',
  path: '/workspaces/:id/change-requests',
  summary: "A workspace's change requests, a page at a time, newest first",
  access: 'user',
  params: WorkspaceParams,
  query: PageQuery,
  response: page(ChangeRequestSummary),
});

export const getWorkspace = endpoint({
  method: 'GET',
  path: '/workspaces/:id',
  summary: "A workspace's files, change requests and activity",
  access: 'user',
  params: WorkspaceParams,
  response: WorkspacePageData,
});

export const updateWorkspaceSettings = endpoint({
  method: 'PATCH',
  path: '/workspaces/:id/settings',
  summary: "Change a workspace's merge rules",
  access: 'session',
  params: WorkspaceParams,
  body: WorkspaceSettingsBody,
  response: WorkspaceRecord,
});

/** The upload becomes version 1 of Main. */
export const addFile = endpoint({
  method: 'POST',
  path: '/workspaces/:id/files',
  summary: 'Add a workbook or document to a workspace',
  access: 'user',
  params: WorkspaceParams,
  files: ['file'],
  body: z.strictObject({ message: z.string().trim().max(500).default('') }),
  response: FileRecord,
});
