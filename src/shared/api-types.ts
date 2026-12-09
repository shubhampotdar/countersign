/**
 * The response types under their earlier names, for the web app's existing
 * imports. They are now inferred from the schemas in src/shared/api/; import
 * from there in new code. This file goes once nothing imports it.
 */
import type { Interaction } from '../engine/browser';

export type {
  ActivityEvent,
  ChangeRequestRecord,
  DiffSummary,
  DraftRecord,
  DraftStatus,
  EventData,
  FileRecord,
  Impact,
  MergeWriter,
  RequestStatus,
  ResolvedConflict,
  User,
  UsersById,
  VersionView,
  WorkspaceRecord,
  WriteMode,
} from './api/records';
export type { CheckFinding, SelfCheck } from './api/engine';
export type {
  Bootstrap,
  ChangeRequestSummary,
  CompareResult,
  KindExample,
  WorkspaceFile,
  WorkspacePageData,
  WorkspaceSummary,
} from './api/workspaces';
export type {
  Blame as BlameResult,
  FileDraft,
  FileHistoryVersion,
  FilePageData,
  KeyOutputValue,
  PlacedCopy,
} from './api/files';
export type { DraftPageData } from './api/drafts';
export type { Comparison, MergedSince, SinceData, VersionModel } from './api/versions';
export type {
  ChangeRequestDiff,
  ChangeRequestPageData,
  CheckRun,
  CommentReply,
  CommentThread,
  ImpactRule,
  Interactions,
  KeyOutputPlacement,
  MergePreview,
  MergeRecord,
  ReviewerState,
  WriterPlan,
} from './api/change-requests';
export type {
  EvidenceCellChange,
  EvidencePack,
  EvidenceParagraphChange,
  EvidencePerson,
  EvidenceStructuralChange,
  EvidenceVersionRef,
} from './api/evidence';

/** One end of an interaction: a cell one side changed. */
export type InteractionEnd = Interaction['from'];
