/**
 * Every engine task (D12), by name. Each takes one object of plain data and
 * returns plain data; files are named by content hash and read from the blob
 * store here, never sent across. `runTask` wraps the outcome in an envelope
 * the request thread can rebuild an error from (protocol.ts).
 */
import { errorInfo } from '../../log';
import type { Envelope } from '../protocol';
import * as comparing from './comparing';
import { refusalOf, type WorkContext } from './context';
import * as files from './files';
import * as marks from './marks';
import * as merging from './merging';
import * as outputs from './outputs';

export const TASKS = {
  validate: files.validate,
  modelJson: files.modelJson,
  notices: files.notices,
  recalcOnOpen: files.recalcOnOpen,
  stamp: files.stamp,
  readCopy: files.readCopy,
  mainPartType: files.mainPartType,
  stampOf: files.stampOf,
  closest: files.closest,
  compareUploads: files.compareUploads,
  editCells: files.editCells,
  editParagraphs: files.editParagraphs,
  redline: files.redline,
  diff: comparing.diff,
  mapAnchor: comparing.mapAnchor,
  blame: comparing.blame,
  traceCell: comparing.traceCell,
  findInComparison: comparing.findInComparison,
  checkList: comparing.checkList,
  checks: comparing.checks,
  evidenceChanges: comparing.evidenceChanges,
  rowMatching: comparing.rowMatching,
  merge: merging.merge,
  plannedWrite: merging.plannedWrite,
  writeMerge: merging.writeMerge,
  selfCheck: merging.selfCheck,
  mergeChecks: merging.mergeChecks,
  interactions: merging.interactions,
  mergedDiff: merging.mergedDiff,
  rebaseMerge: merging.rebaseMerge,
  outputPositions: outputs.positions,
  outputImpact: outputs.impact,
  outline: files.outline,
  sheetWindow: files.sheetWindow,
  marksOf: marks.marksOf,
};

/** A table of tasks: each a function of the worker's context and one argument. */
export type TaskTable = Record<string, (ctx: WorkContext, args: never) => unknown>;

/** Run one task of `table`, its outcome in an envelope. */
export async function runTask(
  table: TaskTable,
  ctx: WorkContext,
  name: string,
  args: unknown,
): Promise<Envelope<unknown>> {
  const task = table[name];
  if (!task) return { ok: false, failure: { errorType: 'UnknownTask', stack: name } };
  try {
    return { ok: true, value: await task(ctx, args as never) };
  } catch (e) {
    const refusal = refusalOf(e);
    return refusal ? { ok: false, refusal } : { ok: false, failure: errorInfo(e) };
  }
}
