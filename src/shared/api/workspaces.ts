/**
 * The app shell (people, workspaces and the home page's examples),
 * comparing two files without storing them, and a workspace: its page, its
 * merge rules, and adding a file to it.
 */
import { z } from 'zod';
import type { KindKey } from '../kinds';
import {
  CheckName,
  Id,
  IdParam,
  MAX_REQUIRED_CHECKS,
  NextCursor,
  page,
  PageQuery,
  Revision,
  UserId,
} from './common';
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
  peoplePage,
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
  /**
   * you, and in the demo the sample people; everyone else you share a
   * workspace with is found with `GET /people`
   */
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
  /** whole counts, for what the page shows as numbers */
  totals: z.object({
    files: z.number().int().min(0),
    openRequests: z.number().int().min(0),
    mergedRequests: z.number().int().min(0),
    closedRequests: z.number().int().min(0),
  }),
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
  /** in a merge of Word documents, two edits to different sentences of one paragraph are combined; off, each such paragraph is a conflict */
  combineWords: z.boolean().optional(),
  /** reported checks (checks.ts), by name, that must have passed on the version under review before merging */
  requiredChecks: z.array(CheckName).max(MAX_REQUIRED_CHECKS).optional(),
  /**
   * the whole map: for a required check, the account whose reports alone count for it (a member
   * who may contribute, best one made for the outside system); a check left out counts anyone's
   * report but the change request's author's
   */
  requiredCheckReporters: z
    .partialRecord(CheckName, UserId)
    .refine((r) => Object.keys(r).length <= MAX_REQUIRED_CHECKS, {
      error: `must name at most ${MAX_REQUIRED_CHECKS} checks`,
    })
    .optional(),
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
  response: peoplePage(WorkspaceFile),
});

/**
 * Which change requests a list shows. Each filter left out matches
 * everything; `status` matches every status when left out.
 */
export const ChangeRequestFilter = PageQuery.extend({
  status: z.enum(['open', 'merged', 'closed']).optional(),
  /** words that must all appear in the title, in any case */
  q: z.string().trim().max(100).optional(),
  author: UserId.optional(),
  /** someone asked to review it */
  reviewer: UserId.optional(),
  file: IdParam.optional(),
});
export type ChangeRequestFilter = z.infer<typeof ChangeRequestFilter>;

export const ChangeRequestSearchResult = ChangeRequestSummary.extend({
  workspace: z.object({ id: Id, name: z.string() }),
});
export type ChangeRequestSearchResult = z.infer<typeof ChangeRequestSearchResult>;

/** Change requests in every workspace you are a member of, newest first. */
export const searchChangeRequests = endpoint({
  method: 'GET',
  path: '/change-requests',
  summary: 'Find change requests across your workspaces, a page at a time, newest first',
  access: 'user',
  query: ChangeRequestFilter.extend({ workspace: IdParam.optional() }),
  response: peoplePage(ChangeRequestSearchResult),
});

export const listWorkspaceChangeRequests = endpoint({
  method: 'GET',
  path: '/workspaces/:id/change-requests',
  summary: "A workspace's change requests, filtered, a page at a time, newest first",
  access: 'user',
  params: WorkspaceParams,
  query: ChangeRequestFilter,
  response: peoplePage(ChangeRequestSummary),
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
  /**
   * `settingsRevision`: of the settings the change was made on. If they have
   * changed since, 409 `changed_since_shown` and nothing is changed.
   */
  body: WorkspaceSettingsBody.extend({ settingsRevision: Revision }),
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
  /** `notices`: what reading the file could not represent (as on its first version) */
  response: FileRecord.extend({ notices: z.array(z.string()) }),
  idempotent: true,
});
