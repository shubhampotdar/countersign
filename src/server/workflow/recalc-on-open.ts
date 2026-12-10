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
  /** the versions its bytes can be shown to descend from (workflow/lineage.ts); none for a new file */
  parents: readonly VersionRow[],
  /** the engine wrote these bytes */
  engineWrote: boolean,
): Promise<string[]> {
  if (engineWrote) return [];
  const notice = await core.results.of('recalcOnOpen', { kind, blob });
  if (!notice) return [];
  // said only when no parent shows that the engine's write is in its line
  for (const parent of parents) if (!(await fromElsewhere(core, kind, parent, notice))) return [];
  return [notice];
}

/** Whether, as far as `parent` shows, a file descending from it that asks is from elsewhere. */
async function fromElsewhere(
  core: WorkflowCore,
  kind: FileKind,
  parent: VersionRow,
  notice: string,
): Promise<boolean> {
  // the parent is the engine's write
  if (parent.writeMode === 'patch' || parent.writeMode === 'rebuild') return false;
  // the parent is a file from elsewhere that asked: so is this, as far as anyone can tell
  if ((JSON.parse(parent.notices ?? '[]') as string[]).includes(notice)) return true;
  // a parent that asked without the notice descends from the engine's write; one that did not
  // ask was recalculated since, and this file asks of its own accord
  return !(await core.results.of('recalcOnOpen', { kind, blob: parent.blob }));
}
