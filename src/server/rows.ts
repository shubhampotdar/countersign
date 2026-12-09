/**
 * One interface per table in db.ts, as `node:sqlite` returns the rows.
 * SQLite has no boolean type, so flags are 0 or 1; JSON columns are strings.
 */
import type { FileKind } from '../engine';

/** 0 or 1. */
export type Flag = number;

export interface UserRow {
  id: string;
  name: string;
  title: string;
  team: string;
  initials: string;
  color: string;
}

export interface WorkspaceRow {
  id: number;
  name: string;
  description: string;
  required_approvals: number;
  require_checks: Flag;
  dismiss_stale_approvals: Flag;
  /** a move of more than this many basis points in a percentage key output needs `impact_approver` */
  impact_bps: number | null;
  impact_approver: string | null;
  created_at: string;
}

export interface FileRow {
  id: number;
  workspace_id: number;
  name: string;
  kind: FileKind;
  created_by: string;
  created_at: string;
  /** set in the same transaction that inserts the file, so never null when read */
  main_version_id: number;
}

export type DraftStatus = 'active' | 'merged' | 'closed';

export interface DraftRow {
  id: number;
  file_id: number;
  name: string;
  created_by: string;
  created_at: string;
  base_version_id: number;
  head_version_id: number;
  status: DraftStatus;
}

/** How a version's bytes were produced. */
export type VersionSource = 'initial' | 'upload' | 'editor' | 'merge';

export interface VersionRow {
  id: number;
  file_id: number;
  /** null for versions of Main */
  draft_id: number | null;
  number: number;
  /** SHA-256 of the bytes, the key in the blob store */
  blob: string;
  size: number;
  parent_id: number | null;
  merge_parent_id: number | null;
  message: string;
  author_id: string;
  created_at: string;
  change_request_id: number | null;
  source: VersionSource;
  original_name: string | null;
  tag: string | null;
  locked: Flag;
  locked_by: string | null;
  locked_at: string | null;
  /** upload | editor writer name | copy | patch | rebuild */
  write_mode: string | null;
  /** JSON string[] */
  notices: string | null;
}

export type ChangeRequestStatus = 'open' | 'merged' | 'closed';

export interface ChangeRequestRow {
  id: number;
  /** numbered per workspace, like pull requests per repository */
  number: number;
  workspace_id: number;
  file_id: number;
  draft_id: number;
  title: string;
  description: string;
  author_id: string;
  status: ChangeRequestStatus;
  created_at: string;
  updated_at: string;
  merged_at: string | null;
  merged_by: string | null;
  merge_version_id: number | null;
}

export type ReviewState = 'approved' | 'changes_requested';

export interface ReviewRow {
  id: number;
  cr_id: number;
  user_id: string;
  state: ReviewState;
  body: string;
  version_id: number;
  created_at: string;
  /** SHA-256 of the exact bytes that were reviewed */
  version_sha: string | null;
  dismissed: Flag;
  dismissed_reason: string | null;
  dismissed_at: string | null;
}

export interface KeyOutputRow {
  id: number;
  file_id: number;
  label: string;
  sheet: string;
  r: number;
  c: number;
  /** the version whose coordinates sheet/r/c refer to; moved forward on every merge */
  version_id: number;
  position: number;
  created_by: string;
  created_at: string;
}

export interface MergeRow {
  id: number;
  cr_id: number;
  base_version_id: number;
  main_version_id: number;
  draft_version_id: number;
  /** null when the self-check refused the merge */
  merged_version_id: number | null;
  merged_by: string;
  created_at: string;
  ok: Flag;
  /** JSON, see MergeDecision */
  decisions: string | null;
  /** JSON SelfCheckResult */
  self_check: string | null;
  writer: string | null;
  /** JSON string[] */
  notices: string | null;
  /** JSON ImpactReport */
  impact: string | null;
  /** JSON, see Interactions */
  interactions: string | null;
}

export interface CommentRow {
  id: number;
  cr_id: number;
  /** set on replies; threads are one level deep */
  parent_id: number | null;
  author_id: string;
  body: string;
  /** JSON Anchor */
  anchor: string | null;
  version_id: number | null;
  resolved: Flag;
  resolved_by: string | null;
  resolved_at: string | null;
  created_at: string;
}

export interface EventRow {
  id: number;
  workspace_id: number | null;
  file_id: number | null;
  cr_id: number | null;
  type: string;
  actor_id: string | null;
  /** JSON object */
  data: string | null;
  created_at: string;
}

export interface CheckRunRow {
  id: number;
  cr_id: number;
  version_id: number;
  check_key: string;
  name: string;
  status: 'running' | 'passed' | 'failed' | 'neutral';
  summary: string;
  /** JSON CheckFinding[] */
  details: string | null;
  runner: string;
  started_at: string;
  completed_at: string | null;
}

export interface DiffSummaryRow {
  a_blob: string;
  b_blob: string;
  engine: string;
  /** JSON diff counts */
  counts: string;
  summary: string;
}
