/**
 * The part of the engine the web app may import: model and diff types, and
 * the pure functions that trace a cell to the edits that moved it. Nothing
 * here depends on Node or on ExcelJS, JSZip or HyperFormula, so it bundles
 * for the browser. Node code imports `./index` instead.
 */
export type {
  AnyDiff,
  AnyModel,
  Anchor,
  ConflictOption,
  ConflictVersion,
  FileKind,
  MergeConflict,
  SelfCheckResult,
} from './types';
export type { CheckFinding } from './checks/types';
// the one table of the kinds of file kept, by name (it imports nothing): uploads, downloads, lists
export {
  acceptFor,
  FILE_KINDS,
  isKind,
  kindFromName,
  mimeOf,
  type KnownKind,
} from './common/file-kinds';
export type { CellChange, CellSnapshot, ChangeType } from './xlsx/classify';
export type { ChangeRun } from './xlsx/runs';
export type {
  AxisEntry,
  DiffCounts,
  MovedRow,
  SheetDiff,
  StructuralChange,
  WorkbookDiff,
} from './xlsx/diff';
// why a chosen key column was not used: one list for the server's evidence and the web
export { KEY_NOT_USED_REASONS, type KeyNotUsedReason } from './xlsx/key-reasons';
export type { CellModel, CellValue, Pos, SheetModel, WorkbookModel } from './xlsx/types';
export type { CellEdit } from './xlsx/write';
export type { Interaction } from './xlsx/deps';
export type { OutputImpact, OutputReading } from './xlsx/outputs';
// RFC 8785 JSON, for the evidence digests the web checks (it imports nothing)
export { canonicalJson } from './common/canonical-json';
export { TRACE_SKIPPED, traceNotice } from './xlsx/formula';
export {
  driversOf,
  driversOfDetailed,
  editsOf,
  outputsFed,
  outputsFedDetailed,
  TRACE_INCOMPLETE,
  type Driver,
  type DriverRef,
  type DriversResult,
  type OutputsFed,
} from './xlsx/trace';
export type { BlockDiff, DocDiff, Segment } from './docx/diff';
export type { DocBlock, DocModel } from './docx/parse';
