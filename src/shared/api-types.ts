/**
 * The JSON the HTTP API returns (src/server/api/, src/server/evidence.ts),
 * typed as the web app reads it. Rows straight from the database keep their
 * snake_case column names; SQLite has no booleans, so flags stored in a column
 * arrive as 0 or 1 unless the server converts them. Each response type lists
 * the fields the web app uses; the server may send more.
 */
import type {
  Anchor,
  CheckFinding,
  DocDiff,
  DocModel,
  FileKind,
  Interaction,
  MergeConflict,
  OutputImpact,
  OutputReading,
  Pos,
  SelfCheckResult,
  WorkbookDiff,
  WorkbookModel,
} from '../engine/browser';
import type { KindKey } from './kinds';

// ------------------------------------------------------------------ people and records

/** Someone the demo can act as (seeded; there is no sign-in). */
export interface User {
  id: string;
  name: string;
  title: string;
  team: string;
  initials: string;
  color: string;
}

/** Users by id, sent with most pages so names can be shown without another request. */
export type UsersById = Partial<Record<string, User>>;

export type RequestStatus = 'open' | 'merged' | 'closed';
export type DraftStatus = 'active' | 'merged' | 'closed';
/** How a version's file was produced: uploaded as is, copied, patched in place, or rebuilt. */
export type WriteMode = 'upload' | 'copy' | 'patch' | 'rebuild';
export type MergeWriter = 'copy' | 'patch' | 'rebuild';

export interface WorkspaceRecord {
  id: number;
  name: string;
  description: string;
  required_approvals: number;
  require_checks: number;
  dismiss_stale_approvals: number;
  /** impact rule: a move of more than this many basis points in a percentage output... */
  impact_bps: number | null;
  /** ...needs approval from this user */
  impact_approver: string | null;
  created_at: string;
}

export interface FileRecord {
  id: number;
  workspace_id: number;
  name: string;
  kind: FileKind;
  created_by: string;
  created_at: string;
  main_version_id: number;
}

export interface DraftRecord {
  id: number;
  file_id: number;
  name: string;
  created_by: string;
  created_at: string;
  base_version_id: number;
  head_version_id: number;
  status: DraftStatus;
}

export interface ChangeRequestRecord {
  id: number;
  number: number;
  workspace_id: number;
  file_id: number;
  draft_id: number;
  title: string;
  description: string;
  author_id: string;
  status: RequestStatus;
  created_at: string;
  updated_at: string;
  merged_at: string | null;
  merged_by: string | null;
  merge_version_id: number | null;
}

/** A version as the API shows it: the stored row with its content hash named `sha256`. */
export interface VersionView {
  id: number;
  file_id: number;
  number: number;
  /** null for versions on Main */
  draft_id: number | null;
  message: string;
  author_id: string;
  created_at: string;
  change_request_id: number | null;
  /** 'initial', 'upload', 'editor' or 'merge' */
  source: string;
  tag: string | null;
  size: number;
  original_name: string | null;
  write_mode: WriteMode | null;
  locked: boolean;
  locked_by: string | null;
  locked_at: string | null;
  sha256: string;
}

/**
 * The payload of an activity event. Which fields are present depends on the
 * event type (`cr.merged` carries `number` and `resolutions`, `version.locked`
 * carries `number` and `tag`, and so on).
 */
export interface EventData {
  name?: string;
  title?: string;
  number?: number;
  message?: string;
  source?: string;
  reviewers?: string[];
  users?: string[];
  body?: string;
  excerpt?: string;
  commentId?: number;
  passed?: number;
  failed?: number;
  total?: number;
  tag?: string | null;
  label?: string;
  sheet?: string;
  addr?: string;
  text?: string;
  matchText?: string;
  writer?: MergeWriter;
  note?: string | null;
  residue?: string[];
  confirmed?: SelfCheck['confirmed'];
  mainMoved?: boolean;
  conflictsResolved?: number;
  resolutions?: ResolvedConflict[];
}

/** One decision recorded when a change request was merged. */
export interface ResolvedConflict {
  id: string;
  sheet: string;
  location: string;
  label?: string;
  choice?: string;
}

export interface ActivityEvent {
  id: number;
  workspace_id: number | null;
  file_id: number | null;
  cr_id: number | null;
  type: string;
  actor_id: string | null;
  data: EventData;
  created_at: string;
}

/** What changed between two versions, as stored for lists (counts are null when nothing did). */
export interface DiffSummary {
  kind: FileKind;
  counts: Record<string, number> | null;
  summary: string;
}

// ------------------------------------------------------------------ GET /bootstrap

export interface WorkspaceSummary extends WorkspaceRecord {
  files: number;
  openRequests: number;
}

/** The change request that best shows one kind of change, for the home page index. */
export interface KindExample {
  kind: KindKey;
  crId: number;
  number: number;
  title: string;
  status: RequestStatus;
  workspaceId: number;
  n: number;
}

export interface Bootstrap {
  app: string;
  users: User[];
  workspaces: WorkspaceSummary[];
  storage: string;
  runner: string;
  examples: KindExample[];
}

// ------------------------------------------------------------------ GET /workspaces/:id

export interface WorkspaceFile extends FileRecord {
  main: VersionView;
  openRequests: number;
  activeDrafts: number;
}

export interface ChangeRequestSummary extends ChangeRequestRecord {
  file: { id: number; name: string; kind: FileKind };
  draft_name: string;
  approvals: number;
  required: number;
  ready: boolean;
  comments: number;
  checks: { total: number; failed: number };
  reviewers: string[];
  diff: DiffSummary;
}

export interface WorkspacePageData {
  workspace: WorkspaceRecord;
  files: WorkspaceFile[];
  requests: ChangeRequestSummary[];
  activity: ActivityEvent[];
  users: UsersById;
}

// ------------------------------------------------------------------ GET /files/:id

export interface FileHistoryVersion extends VersionView {
  /** the change request whose merge produced this version */
  cr: { id: number; number: number; title: string; author_id: string } | null;
  /** what this version changed compared with the one before it */
  changes: DiffSummary | null;
}

export interface FileDraft extends DraftRecord {
  head: VersionView;
  base: VersionView;
  /** number of versions in the draft */
  versions: number;
  /** the draft's latest change request, if it has one */
  cr?: { id: number; number: number; title: string; status: RequestStatus };
}

export interface KeyOutputValue {
  id: number;
  label: string;
  kind: OutputImpact['kind'];
  reading: OutputReading | null;
}

export interface FilePageData {
  file: FileRecord;
  workspace: WorkspaceRecord;
  main: VersionView;
  /** versions on Main, newest first */
  versions: FileHistoryVersion[];
  drafts: FileDraft[];
  activity: ActivityEvent[];
  keyOutputs: KeyOutputValue[];
  users: UsersById;
}

/** GET /files/:id/blame: who last changed a cell or paragraph on Main (null when unknown). */
export interface BlameResult {
  version: { id: number; number: number; created_at: string; message: string };
  cr: { id: number; number: number; title: string } | null;
  author: User;
}

// ------------------------------------------------------------------ key outputs and rules

/** What a draft, change request or merge does to the key outputs. */
export interface Impact {
  mode: 'draft' | 'merge' | 'merged' | 'since';
  from: string;
  to: string;
  rows: OutputImpact[];
  note: string | null;
}

/** The workspace's impact rule applied to one change request. */
export interface ImpactRule {
  bps: number;
  approver: string;
  approverName: string;
  approverTitle?: string;
  applies: boolean;
  /** the outputs that move more than the rule allows */
  triggered: { id: number; label: string; bps: number | null; deltaText: string }[];
  satisfied: boolean;
}

/** Where each key output sits in the two versions a diff compares. */
export interface KeyOutputPlacement {
  id: number;
  label: string;
  before: Pos | null;
  after: Pos | null;
}

// ------------------------------------------------------------------ GET /drafts/:id

export interface DraftPageData {
  draft: DraftRecord;
  file: FileRecord;
  workspace: WorkspaceRecord;
  /** draft versions, newest first */
  versions: VersionView[];
  base: VersionView;
  head: VersionView;
  cr: ChangeRequestRecord | null;
  summary: string;
  counts: Record<string, number> | null;
  impact: Impact | null;
  mainMoved: boolean;
  mainVersion: VersionView;
  users: UsersById;
}

// ------------------------------------------------------------------ GET /versions/:id/view

export type VersionModel =
  | { kind: 'xlsx'; version: VersionView; model: WorkbookModel }
  | { kind: 'docx'; version: VersionView; model: DocModel };

/** A diff together with the two models it compares, told apart by file kind. */
export type Comparison =
  | { kind: 'xlsx'; diff: WorkbookDiff; before: WorkbookModel; after: WorkbookModel }
  | { kind: 'docx'; diff: DocDiff; before: DocModel; after: DocModel };

// ------------------------------------------------------------------ GET /files/:id/since/:vid

/** A change request merged into Main after a given version. */
export interface MergedSince {
  id: number;
  number: number;
  title: string;
  author_id: string;
  version_number: number;
  merged_at: string;
  merged_by: string;
}

export interface SinceData {
  from: VersionView;
  to: VersionView;
  diff: WorkbookDiff | DocDiff;
  before: WorkbookModel | DocModel;
  after: WorkbookModel | DocModel;
  crs: MergedSince[];
  impact: Impact | null;
  users: UsersById;
}

// ------------------------------------------------------------------ POST /compare

export type CompareResult = Comparison & {
  names: { a: string; b: string };
  sizes: { a: number; b: number };
  ms: number;
};

// ------------------------------------------------------------------ change requests

export interface ReviewerState {
  user_id: string;
  state: 'approved' | 'changes_requested' | 'dismissed' | 'pending';
  at: string | null;
  body: string;
  requiredByRule: boolean;
  version_number: number | null;
  version_sha: string | null;
  /** approved an earlier draft version than the one under review */
  stale: boolean;
  dismissed_reason: string | null;
}

export type { CheckFinding };

export interface CheckRun {
  id: number;
  check_key: string;
  name: string;
  status: 'running' | 'passed' | 'failed' | 'neutral';
  summary: string;
  details: CheckFinding[];
  runner: string;
  started_at: string;
  completed_at: string | null;
}

/** One end of an interaction: a cell one side changed. */
export type InteractionEnd = Interaction['from'];

/** Changes that do not overlap but meet in the formulas, so the merged numbers are new. */
export interface Interactions {
  pairs: Interaction[];
  sharedOutputs: string[];
}

/** The verdict of re-reading a merged file and comparing it with both sides. */
export interface SelfCheck extends SelfCheckResult {
  /** why no check was needed: set when the merge copied the reviewed draft as it was */
  note?: string;
}

export interface MergeRecord {
  id: number;
  created_at: string;
  merged_by: string;
  writer: MergeWriter | null;
  notices: string[];
  self_check: SelfCheck | null;
}

/** Which writer a merge would use, and what to warn about before merging. */
export interface WriterPlan {
  writer: MergeWriter;
  notices: string[];
  reason?: string;
}

export interface CommentReply {
  id: number;
  author_id: string;
  body: string;
  created_at: string;
}

/** A comment thread, its anchor followed onto the latest draft version. */
export interface CommentThread {
  id: number;
  cr_id: number;
  author_id: string;
  body: string;
  created_at: string;
  anchor: Anchor | null;
  originalAnchor: Anchor | null;
  /** the cell or paragraph it was left on no longer exists */
  outdated: boolean;
  resolved: boolean;
  resolved_by: string | null;
  replies: CommentReply[];
}

export interface ChangeRequestPageData {
  cr: ChangeRequestRecord;
  file: FileRecord;
  workspace: WorkspaceRecord;
  draft: DraftRecord;
  base: VersionView;
  head: VersionView;
  main: VersionView;
  mergedVersion: VersionView | null;
  writerPlan: WriterPlan | null;
  interactions: Interactions | null;
  mergeRecord: MergeRecord | null;
  reviewers: ReviewerState[];
  approvals: number;
  required: number;
  blockers: string[];
  rule: ImpactRule | null;
  impact: Impact | null;
  checks: CheckRun[];
  requireChecks: boolean;
  timeline: ActivityEvent[];
  versions: VersionView[];
  summary: string;
  counts: WorkbookDiff['counts'] | DocDiff['counts'];
  merge: { mainMoved: boolean; conflicts: number; mainVersionsSince: number };
  threads: CommentThread[];
  users: UsersById;
}

/** GET /change-requests/:id/diff */
export type ChangeRequestDiff = Comparison & {
  from: VersionView;
  to: VersionView;
  /** workbooks only */
  outputs: KeyOutputPlacement[] | null;
  threads: CommentThread[];
  users: UsersById;
};

/**
 * A conflict as the merge screen shows it. Documents add two kinds the engine's
 * `MergeConflict` does not list yet; `detail` holds the word changes as JSON there.
 */
/** POST /change-requests/:id/merge-preview */
export interface MergePreview {
  mainMoved: boolean;
  conflicts: MergeConflict[];
  unresolved: number;
  /** what was combined automatically: cells or paragraphs from each side, rows inserted */
  stats: Record<string, number>;
  impact: Impact | null;
  writer: WriterPlan | null;
  interactions: Interactions | null;
  blockers: string[];
  approvals: number;
  required: number;
  rule: ImpactRule | null;
}

/** POST /files/:id/place: which version a returned copy was based on. */
export interface PlacedCopy {
  /** content hash of the upload, to open it as a draft next */
  token: string;
  how: 'stamp' | 'guess';
  /** share of matching content, for a guess */
  similarity: number | null;
  stamp: { downloadedAt: string; downloadedBy: string | null } | null;
  /** a stamp from another file, ignored */
  foreignStamp: { fileName: string; label: string } | null;
  version: {
    id: number;
    number: number;
    draft_id: number | null;
    tag: string | null;
    locked: boolean;
    created_at: string;
    label: string;
  };
  draft: { id: number; name: string; status: DraftStatus; base_version_id: number } | null;
  isCurrentMain: boolean;
  mainNumber: number;
  summary: string;
  unchanged: boolean;
  suggestion: 'new-draft' | 'add-to-draft' | 'new-draft-from-base';
  originalName: string;
}

// ------------------------------------------------------------------ GET /change-requests/:id/evidence

export interface EvidencePerson {
  id: string;
  name: string;
  title: string;
}

export interface EvidenceVersionRef {
  id: number;
  label: string;
  number: number;
  sha256: string;
  size: number;
}

export interface EvidenceCellChange {
  sheet: string;
  cell: string;
  wasCell?: string;
  label: string | null;
  type: string;
  before: { value: string; formula: string | null };
  after: { value: string; formula: string | null };
}

export interface EvidenceStructuralChange {
  kind: string;
  sheet: string;
  from?: string;
  index?: number;
  label?: string | null;
}

export interface EvidenceParagraphChange {
  change: string;
  section: string | null;
  before: string | null;
  after: string | null;
}

export interface EvidencePack {
  format: string;
  generatedAt: string;
  generatedBy: EvidencePerson | null;
  generator: string;
  changeRequest: {
    number: number;
    title: string;
    reason: string | null;
    status: RequestStatus;
    workspace: string;
    file: string;
    fileType: FileKind;
    author: EvidencePerson | null;
    openedAt: string;
    mergedAt: string | null;
    mergedBy: EvidencePerson | null;
    draft: string;
  };
  fileHashes: {
    algorithm: string;
    startingPoint: EvidenceVersionRef | null;
    finalDraftVersion: EvidenceVersionRef | null;
    mainBeforeMerge: EvidenceVersionRef | null;
    mergedMain: EvidenceVersionRef | null;
  };
  whatChanged: {
    summary: string;
    recalculatedCells?: number;
    /** workbooks */
    cells?: EvidenceCellChange[];
    structural?: EvidenceStructuralChange[];
    /** documents */
    paragraphs?: EvidenceParagraphChange[];
  };
  keyOutputImpact: {
    comparison: string;
    outputs: {
      output: string;
      cell: string | null;
      before: string | null;
      after: string | null;
      change: string;
      bps: number | null;
    }[];
    note: string | null;
  } | null;
  rules: {
    requiredApprovals: number;
    checksMustPass: boolean;
    approvalsDismissedOnNewVersion: boolean;
    impactRule: string | null;
    impactRuleTriggeredBy: string[];
    impactRuleSatisfied?: boolean;
  };
  versions: {
    version: number;
    author: EvidencePerson | null;
    at: string;
    message: string;
    how: string;
    originalFileName: string | null;
    sha256: string;
    size: number;
  }[];
  reviews: {
    reviewer: EvidencePerson | null;
    decision: string;
    at: string;
    comment: string | null;
    reviewedVersion: EvidenceVersionRef | null;
    sha256: string | null;
    matchesFinalDraft: boolean;
    dismissed: boolean;
    dismissedReason: string | null;
    dismissedAt: string | null;
  }[];
  checks: {
    check: string;
    key: string;
    result: string;
    summary: string;
    findings: CheckFinding[];
    ranOn: EvidenceVersionRef | null;
    runner: string;
    startedAt: string;
    completedAt: string | null;
  }[];
  conflicts: {
    location: string;
    label: string | null;
    problem: string;
    startingPoint: string | null;
    main: string | null;
    draft: string | null;
    decision: string;
    decidedBy: EvidencePerson | null;
    decidedAt: string;
  }[];
  merge: {
    at: string;
    by: EvidencePerson | null;
    writer: string;
    notices: string[];
    selfCheck: SelfCheck | null;
    refusedAttempts: { at: string; by: EvidencePerson | null; residue: string[] }[];
  } | null;
  comments: { threads: number; resolved: number };
  auditTrail: { at: string; by: EvidencePerson | null; event: string; data: EventData }[];
}
