/**
 * Array formulas and data tables: ranges Excel treats as one thing. A row or
 * column edit may move one whole or delete one whole, never cut one (Excel:
 * “You can't change part of an array”).
 */
import { toA1 } from './a1';
import { cellList } from './types';
import type { Span } from './conflicts';
import type { SheetModel } from './types';

/** The ranges of a sheet's array formulas (spilled ones included) and data tables. */
export function spanRanges(sheet: SheetModel): Array<{ kind: Span['kind']; ref: string }> {
  const out: Array<{ kind: Span['kind']; ref: string }> = [];
  // a data table is the cells holding one TABLE formula: its extent is theirs
  const tables = new Map<string, { r1: number; c1: number; r2: number; c2: number }>();
  for (const cell of cellList(sheet)) {
    if (cell.spill) out.push({ kind: 'array formula', ref: cell.spill });
    if (!cell.formula?.startsWith('TABLE(')) continue;
    const box = tables.get(cell.formula);
    if (!box) tables.set(cell.formula, { r1: cell.r, c1: cell.c, r2: cell.r, c2: cell.c });
    else {
      box.r1 = Math.min(box.r1, cell.r);
      box.c1 = Math.min(box.c1, cell.c);
      box.r2 = Math.max(box.r2, cell.r);
      box.c2 = Math.max(box.c2, cell.c);
    }
  }
  for (const box of tables.values())
    out.push({ kind: 'data table', ref: `${toA1(box.r1, box.c1)}:${toA1(box.r2, box.c2)}` });
  return out;
}

/**
 * The array formula or data table a row edit would cut, or null: deleting a
 * row of one that has others, or inserting a row between its first and last.
 */
export function cutByRowEdit(
  sheet: SheetModel,
  kind: 'insertRow' | 'deleteRow',
  row: number,
): { kind: Span['kind']; ref: string } | null {
  for (const range of spanRanges(sheet)) {
    const [top, bottom] = range.ref.split(':').map((end) => Number(/\d+$/.exec(end)?.[0]));
    if (!(bottom > top)) continue;
    if (kind === 'deleteRow' ? row >= top && row <= bottom : row > top && row <= bottom)
      return range;
  }
  return null;
}
