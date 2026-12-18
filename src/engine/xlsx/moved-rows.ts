/**
 * Rows a side moved whole (the fifteenth review, the guard, probe g03 O3).
 * The row alignment keeps rows in order, so a side that sorts its rows reads
 * as some rows deleted and as many added elsewhere. Where a deleted row and
 * an added one are the same row exactly (every cell, its formulas as they
 * read from their own row), and no other deleted or added row is, the row
 * was moved: no other reading comes close, so nobody is asked. A reference
 * to another sheet is read both ways: from the formula's row (a sort may
 * shift it with the row) and as written (a row cut and pasted keeps it; the
 * round-18 census, imball0202's Williams and Citizens-Griffith rows, which
 * read as deleted and added, so the merge kept both copies). The other
 * side's edits of that row go with it (merge.ts movesCarried), where they
 * met a deletion before.
 */
import type { AlignPair } from '../common/align';
import { cellList } from './types';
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
  for (const cell of cellList(sheet)) {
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
  asWritten = false,
): string | undefined {
  const parts: string[] = [];
  for (const cell of cells ?? []) {
    const content = cellText(cell, asWritten);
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
  // read from their own rows first, then the rows left with references to other sheets as written
  for (const asWritten of [false, true]) {
    const taken = new Set(out.values());
    const [from, to] = [
      deleted.filter((row) => !out.has(row)),
      added.filter((row) => !taken.has(row)),
    ];
    const gone = keyed(from, (row) => rowKey(baseRows.get(row), (c) => columns.get(c), asWritten));
    const come = keyed(to, (row) => rowKey(sideRows.get(row), (c) => c, asWritten));
    for (const [text, rowsGone] of gone) {
      const rowsCome = come.get(text);
      if (rowsGone.length === 1 && rowsCome?.length === 1) out.set(rowsGone[0], rowsCome[0]);
    }
  }
  return out;
}

/**
 * A cell's content as `rowKey` reads it, formulas from their own row (with
 * `asWritten`, references to other sheets as written); undefined when empty.
 */
export function cellText(cell: CellModel | undefined, asWritten = false): string | undefined {
  if (!cell) return undefined;
  if (cell.formula)
    return `F${relativeSignature(cell.formula, cell.r, cell.c, undefined, undefined, asWritten)}`;
  return cell.value === null || cell.value === undefined || cell.value === ''
    ? undefined
    : `V${valueToString(cell.value)}`;
}

/** Most deleted-by-added row comparisons tried for records moved and edited (a larger sort is read exactly only). */
const MOST_COMPARED = 200_000;

/** Each row's cells by column (`column` maps it), as `cellText` reads them both ways. */
function rowCells(
  cells: readonly CellModel[] | undefined,
  column: (c: number) => number | undefined,
): Map<number, [string, string]> | undefined {
  const out = new Map<number, [string, string]>();
  for (const cell of cells ?? []) {
    const text = cellText(cell);
    if (text === undefined) continue;
    const at = column(cell.c);
    if (at === undefined) return undefined;
    out.set(at, [text, cellText(cell, true) ?? text]);
  }
  return out.size ? out : undefined;
}

/** The better of a held best match and a new one: a tie is no match (row null). */
function best(
  score: number,
  held: { score: number; row: number | null } | undefined,
  row: number,
): { score: number; row: number | null } {
  if (!held || score > held.score) return { score, row };
  return score === held.score ? { score, row: null } : held;
}

/** How many columns two rows hold the same, and how many columns either fills. */
function likeness(
  a: Map<number, [string, string]>,
  b: Map<number, [string, string]>,
): { same: number; all: number } {
  let same = 0;
  let both = 0;
  for (const [column, [read, written]] of a) {
    const other = b.get(column);
    if (!other) continue;
    both++;
    if (other[0] === read || other[1] === written) same++;
  }
  return { same, all: a.size + b.size - both };
}

/**
 * The rows of `base` the side deleted and added elsewhere with an edit (the
 * sixteenth review, must 1): beside the exact moves (`exact`), each deleted
 * row to the added row that holds most of its cells the same (at least two,
 * and at most a quarter of them changed, one at least allowed: a record whose
 * name and amount both changed is another record), when each is
 * the other's only best match. A record sorted and retyped is one record.
 */
/**
 * Rows deleted at one place and added at another holding the same value in
 * the key column the person chose (E5): one record moved, however the rest
 * of it changed. The key holds no value twice in either version (align.ts
 * `keyColumnCheck`), so each value names one record. `found`: moves already
 * read, left as they are.
 */
export function keyedMovedRows(
  base: SheetModel,
  side: SheetModel,
  rows: readonly AlignPair[],
  key: { a: number; b: number },
  found: ReadonlyMap<number, { row: number }>,
): Map<number, number> {
  const taken = new Set([...found.values()].map((move) => move.row));
  const added = new Map<string, number>();
  for (const pair of rows) {
    if (pair.a !== null || pair.b === null || taken.has(pair.b + 1)) continue;
    const text = cellText(side.cells[`${pair.b + 1}:${key.b}`]);
    if (text !== undefined && text !== '') added.set(text, pair.b + 1);
  }
  const out = new Map<number, number>();
  if (!added.size) return out;
  for (const pair of rows) {
    if (pair.a === null || pair.b !== null || found.has(pair.a + 1)) continue;
    const text = cellText(base.cells[`${pair.a + 1}:${key.a}`]);
    const to = text === undefined ? undefined : added.get(text);
    if (to !== undefined) out.set(pair.a + 1, to);
  }
  return out;
}

export function editedMovedRows(
  base: SheetModel,
  side: SheetModel,
  rows: readonly AlignPair[],
  cols: readonly AlignPair[],
  exact: ReadonlyMap<number, number>,
): Map<number, number> {
  const taken = new Set(exact.values());
  const deleted: number[] = [];
  const added: number[] = [];
  for (const pair of rows) {
    if (pair.a !== null && pair.b === null && !exact.has(pair.a + 1)) deleted.push(pair.a + 1);
    if (pair.a === null && pair.b !== null && !taken.has(pair.b + 1)) added.push(pair.b + 1);
  }
  const out = new Map<number, number>();
  if (!deleted.length || !added.length || deleted.length * added.length > MOST_COMPARED) return out;
  const columns = partners(cols);
  const [baseRows, sideRows] = [byRow(base), byRow(side)];
  const gone = deleted.flatMap((row) => {
    const cells = rowCells(baseRows.get(row), (c) => columns.get(c));
    return cells ? [{ row, cells }] : [];
  });
  const come = added.flatMap((row) => {
    const cells = rowCells(sideRows.get(row), (c) => c);
    return cells ? [{ row, cells }] : [];
  });
  // each deleted row's best added row, and each added row's best deleted row: a tie is no match
  const bestOfGone = new Map<number, { score: number; row: number | null }>();
  const bestOfCome = new Map<number, { score: number; row: number | null }>();
  for (const a of gone)
    for (const b of come) {
      const { same, all } = likeness(a.cells, b.cells);
      if (same < 2 || all - same > Math.max(1, Math.floor(all / 4))) continue;
      bestOfGone.set(a.row, best(same, bestOfGone.get(a.row), b.row));
      bestOfCome.set(b.row, best(same, bestOfCome.get(b.row), a.row));
    }
  for (const [row, { row: to }] of bestOfGone)
    if (to !== null && bestOfCome.get(to)?.row === row) out.set(row, to);
  return out;
}
