/**
 * A workbook that asks Excel to recalculate it when it is opened says its
 * stored values may be out of date. When the engine wrote it, or it descends
 * from a version the engine wrote, the marks say which formulas were not
 * recalculated (work/tasks/marks.ts), and nothing more is said. Otherwise no
 * marks say which cells, so its version carries the engine's notice instead.
 * The engine cannot tell its own writes from others' by the file, so the line
 * of versions decides.
 */
import type { FileKind } from '../../engine';
import type { VersionRow } from '../db/tables/versions';
import type { WorkflowCore } from './core';

/** The notice for a version about to be stored as `blob`, or none. */
export async function recalcOnOpenNotices(
  core: WorkflowCore,
  kind: FileKind,
  blob: string,
  /** the version its bytes were made from; null for a new file */
  parent: VersionRow | null,
  /** the engine wrote these bytes */
  engineWrote: boolean,
): Promise<string[]> {
  if (engineWrote) return [];
  const notice = await core.results.of('recalcOnOpen', { kind, blob });
  if (!notice) return [];
  if (!parent) return [notice];
  // the parent is the engine's write
  if (parent.writeMode === 'patch' || parent.writeMode === 'rebuild') return [];
  // the parent is a file from elsewhere that asked: so is this, as far as anyone can tell
  if ((JSON.parse(parent.notices ?? '[]') as string[]).includes(notice)) return [notice];
  // a parent that asked without the notice descends from the engine's write; one that did not
  // ask was recalculated since, and this file asks of its own accord
  return (await core.results.of('recalcOnOpen', { kind, blob: parent.blob })) ? [] : [notice];
}
