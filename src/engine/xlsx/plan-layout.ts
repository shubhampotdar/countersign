/**
 * Where each row and column of a side landed in the merged file, as the
 * merge's plan placed them: the layout the self-check would otherwise find
 * by aligning each side with the file read back, which on a workbook of half
 * a million cells was most of the check's time (three alignments of every
 * sheet, each as costly as a diff).
 *
 * Taking the plan's layout does not take the plan's word for what is in the
 * file. The check still compares every cell at the place the layout gives,
 * and every difference it finds there must be one side's change or a
 * decision. A wrong layout can only make it compare the wrong cells, which
 * differ, and so are named: it cannot hide a cell that is missing or wrong.
 * What a layout could hide is a row or column the plan does not know of, so
 * the plan's layout is used only when the file read back has the plan's
 * sheets, in its order, and no row or column past the plan's; otherwise the
 * check aligns as before.
 */
import type { AlignPair } from '../common/align';
import { axisMapFrom, type SheetAlignment, type SheetPair } from './align';
import type { DiffContext } from './diff';
import { AxisMap, type SheetTransform } from './formula';
import { recordsOf, sourceSheetName, type MergePlan, type Origin, type SourceSide } from './plan';
import type { WorkbookModel } from './types';

/**
 * The pairs of one axis: each line of the side (1..`length`) with the merged
 * line it became, or deleted; each merged line from nowhere on the side,
 * inserted. Null when the plan's lines of the side are not in order or not
 * on the side.
 */
function axisPairs(
  origins: Origin[],
  side: SourceSide,
  length: number,
  mergedLength: number,
): AlignPair[] | null {
  const pairs: AlignPair[] = [];
  let next = 1;
  for (let i = 0; i < origins.length; i++) {
    const at = origins[i][side];
    if (at === undefined) {
      if (i < mergedLength) pairs.push({ a: null, b: i, kind: 'inserted' });
      continue;
    }
    if (at < next || at > length) return null;
    for (; next < at; next++) pairs.push({ a: next - 1, b: null, kind: 'deleted' });
    // a planned line the file does not reach is empty there: the side's line is not in it
    pairs.push(
      i < mergedLength
        ? { a: at - 1, b: i, kind: 'exact' }
        : { a: at - 1, b: null, kind: 'deleted' },
    );
    next = at + 1;
  }
  for (; next <= length; next++) pairs.push({ a: next - 1, b: null, kind: 'deleted' });
  return pairs;
}

/** The layout from `from` (the plan's `side`) to `merged`, or undefined when the file is not laid out as planned. */
export function planLayout(
  plan: MergePlan,
  side: SourceSide,
  from: WorkbookModel,
  merged: WorkbookModel,
): DiffContext | undefined {
  if (plan.sheets.length !== merged.sheets.length) return undefined;
  const pairs: SheetPair[] = [];
  const alignments = new Map<number, SheetAlignment>();
  const transforms = new Map<string, SheetTransform>();
  const placed = new Set<number>();
  for (let b = 0; b < plan.sheets.length; b++) {
    const planned = plan.sheets[b];
    const mergedSheet = merged.sheets[b];
    if (planned.name.toLowerCase() !== mergedSheet.name.toLowerCase()) return undefined;
    if (mergedSheet.rowCount > planned.rows.length || mergedSheet.colCount > planned.cols.length)
      return undefined;
    const name = sourceSheetName(planned, side);
    if (name === undefined) {
      pairs.push({ a: null, b });
      continue;
    }
    const a = from.sheets.findIndex((sheet) => sheet.name.toLowerCase() === name.toLowerCase());
    if (a < 0 || placed.has(a)) return undefined;
    placed.add(a);
    const sheet = from.sheets[a];
    const rows = axisPairs(planned.rows, side, sheet.rowCount, mergedSheet.rowCount);
    const cols = axisPairs(planned.cols, side, sheet.colCount, mergedSheet.colCount);
    if (!rows || !cols) return undefined;
    pairs.push({ a, b });
    alignments.set(a, { rows, cols });
    // where references move: by every planned line, those the file does not reach included.
    // A planned line left empty at the end (the draft deleted the one row that reached a
    // column) is still there, not deleted: a reference to it, or past it, does not move.
    const rowMoves = axisPairs(planned.rows, side, sheet.rowCount, planned.rows.length);
    const colMoves = axisPairs(planned.cols, side, sheet.colCount, planned.cols.length);
    if (!rowMoves || !colMoves) return undefined;
    transforms.set(sheet.name.toLowerCase(), {
      newName: mergedSheet.name,
      // a cell of a record moved, on a line of the side the merge left out, is where the record is
      rows: axisMapFrom(rowMoves, sheet.rowCount, planned.rows.length).withRecords(
        recordsOf(planned.rows, side),
      ),
      cols: axisMapFrom(colMoves, sheet.colCount, planned.cols.length),
    });
  }
  // the side's sheets the merged file does not have
  from.sheets.forEach((sheet, a) => {
    if (placed.has(a)) return;
    pairs.push({ a, b: null });
    transforms.set(sheet.name.toLowerCase(), {
      newName: null,
      rows: AxisMap.identity(),
      cols: AxisMap.identity(),
    });
  });
  return { match: { pairs }, alignments, transforms };
}
