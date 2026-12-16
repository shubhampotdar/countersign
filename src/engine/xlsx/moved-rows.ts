/**
 * Rows a side moved whole (the fifteenth review, the guard, probe g03 O3).
 * The row alignment keeps rows in order, so a side that sorts its rows reads
 * as some rows deleted and as many added elsewhere. Where a deleted row and
 * an added one are the same row exactly (every cell, its formulas as they
 * read from their own row), and no other deleted or added row is, the row
 * was moved: no other reading comes close, so nobody is asked. The other
 * side's edits of that row go with it (merge.ts movesCarried), where they
 * met a deletion before.
 */
import type { AlignPair } from '../common/align';
import { relativeSignature } from './formula';
import type { CellModel, SheetModel } from './types';
import { valueToString } from './values';

/** Each 1-based line `pairs` pairs to its partner, 1-based. */
function partners(pairs: readonly AlignPair[]): Map<number, number> {
  const out = new Map<number, number>();
  for (const pair of pairs) if (pair.a !== null && pair.b !== null) out.set(pair.a + 1, pair.b + 1);
  return out;
}

/** Each row's cells, by 1-based row. */
function byRow(sheet: SheetModel): Map<number, CellModel[]> {
  const out = new Map<number, CellModel[]>();
  for (const cell of Object.values(sheet.cells)) {
    const list = out.get(cell.r);
    if (list) list.push(cell);
    else out.set(cell.r, [cell]);
  }
  return out;
}

/** A row as one text: each cell by its column (`column` maps it), formulas read from their own row. */
function rowKey(
  cells: readonly CellModel[] | undefined,
  column: (c: number) => number | undefined,
): string | undefined {
  const parts: string[] = [];
  for (const cell of cells ?? []) {
    const content = cell.formula
      ? `F${relativeSignature(cell.formula, cell.r, cell.c)}`
      : cell.value === null || cell.value === undefined || cell.value === ''
        ? undefined
        : `V${valueToString(cell.value)}`;
    if (content === undefined) continue;
    const at = column(cell.c);
    // a cell in a column the side removed: the row is not the same row
    if (at === undefined) return undefined;
    parts.push(`${at}\u0002${content}`);
  }
  if (!parts.length) return undefined;
  return parts.toSorted().join('\u0001');
}

const keyed = (list: number[], key: (row: number) => string | undefined) => {
  const found = new Map<string, number[]>();
  for (const row of list) {
    const text = key(row);
    if (text === undefined) continue;
    const rowsOf = found.get(text);
    if (rowsOf) rowsOf.push(row);
    else found.set(text, [row]);
  }
  return found;
};

/**
 * The rows of `base` the side deleted, each to the row it added that is the
 * same row exactly, when that row is the only one of the deleted and of the
 * added rows to read so (1-based rows).
 */
export function movedRows(
  base: SheetModel,
  side: SheetModel,
  rows: readonly AlignPair[],
  cols: readonly AlignPair[],
): Map<number, number> {
  const deleted: number[] = [];
  const added: number[] = [];
  for (const pair of rows) {
    if (pair.a !== null && pair.b === null) deleted.push(pair.a + 1);
    if (pair.a === null && pair.b !== null) added.push(pair.b + 1);
  }
  const out = new Map<number, number>();
  if (!deleted.length || !added.length) return out;
  const columns = partners(cols);
  const [baseRows, sideRows] = [byRow(base), byRow(side)];
  const gone = keyed(deleted, (row) => rowKey(baseRows.get(row), (c) => columns.get(c)));
  const come = keyed(added, (row) => rowKey(sideRows.get(row), (c) => c));
  for (const [text, from] of gone) {
    const to = come.get(text);
    if (from.length === 1 && to?.length === 1) out.set(from[0], to[0]);
  }
  return out;
}
