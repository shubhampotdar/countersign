/**
 * Find in this sheet: the cells of either version whose shown text or formula holds the words
 * looked for, placed where the grid draws them. A cell matched on the earlier version is the one
 * the grid draws in its place (the later version's, unless its row or column was deleted), so a
 * changed cell is found by its old value too. Matches come in the grid's order, row by row.
 */
import type { CellModel, SheetModel } from '../../../engine/browser';
import type { SheetDiff } from '../../../shared/api/engine';
import { FIND_SHOWN, foldForFind, type FoundCell } from '../../../shared/api/versions';
import type { Selection } from '../sheet-grid/addresses';
import { cellAt } from '../sheet-grid/axis';

export interface FindAnswer {
  /** the cells to step through, in the grid's order */
  places: Selection[];
  /** how many in all, which may be more than `places` */
  count: number;
  /** there are more than `count` */
  more: boolean;
}

export type FindIn = (words: string) => Promise<FindAnswer>;

/** Where each row or column number of one version sits in the grid. */
function places(axis: SheetDiff['rows'], side: 'old' | 'new'): Map<number, number> {
  const at = new Map<number, number>();
  axis.forEach((entry, index) => {
    const n = side === 'new' ? entry.new : entry.old;
    if (n !== null && n !== undefined) at.set(n, index);
  });
  return at;
}

/** Cells matched on either version, as drawn in the grid: each once, in the grid's order. */
export function placeMatches(
  sheet: SheetDiff,
  found: Pick<FoundCell, 'side' | 'r' | 'c'>[],
): Selection[] {
  const rows = { old: places(sheet.rows, 'old'), new: places(sheet.rows, 'new') };
  const cols = { old: places(sheet.cols, 'old'), new: places(sheet.cols, 'new') };
  const byPlace = new Map<number, Selection>();
  for (const cell of found) {
    const ri = rows[cell.side].get(cell.r);
    const ci = cols[cell.side].get(cell.c);
    if (ri === undefined || ci === undefined) continue;
    const drawn = cellAt(sheet.rows[ri], sheet.cols[ci]);
    if (drawn) byPlace.set(ri * sheet.cols.length + ci, drawn);
  }
  return [...byPlace.entries()].toSorted(([a], [b]) => a - b).map(([, place]) => place);
}

/** Whether a cell's shown text or formula holds the (folded) words, folded as the server's search folds them. */
function holds(cell: CellModel, words: string): boolean {
  return (
    foldForFind(cell.text ?? '').includes(words) || foldForFind(cell.formula ?? '').includes(words)
  );
}

/** A search of the sheets at hand (a comparison whose workbooks are loaded whole). */
export function findLocally(
  sheet: SheetDiff,
  before: SheetModel | undefined,
  after: SheetModel | undefined,
  words: string,
): FindAnswer {
  // any case, and no accents, as the server's search and a browser's find
  const looked = foldForFind(words.trim());
  if (!looked) return { places: [], count: 0, more: false };
  const found: Pick<FoundCell, 'side' | 'r' | 'c'>[] = [];
  for (const [side, model] of [
    ['new', after],
    ['old', before],
  ] as const) {
    for (const cell of Object.values(model?.cells ?? {})) {
      if (holds(cell, looked)) found.push({ side, r: cell.r, c: cell.c });
    }
  }
  const all = placeMatches(sheet, found);
  // stepped through as far as the server's search names: the same on every comparison
  return { places: all.slice(0, FIND_SHOWN), count: all.length, more: false };
}
