/**
 * How a sheet's rows were matched between the two versions (R3, E5), as the engine reports it in
 * `SheetDiff.rowMatching`. Read defensively: the diff comes from the server, maybe saved before
 * the field (or a part of it), and one holding something else says nothing rather than something
 * wrong.
 */
import type { KeyNotUsedReason, SheetDiff } from '../../../engine/browser';
import { colLetters } from '../sheet-grid/addresses';
import { isKeyNotUsedReason } from './key-reasons';

/** A column of the earlier version, by number (1-based), and the heading above its records. */
export interface KeyColumn {
  column: number;
  /** the text above the first record; '' when there is none */
  header: string;
}

export interface RowMatching {
  /**
   * 'key': paired by the value in one column; 'content': by what the rows hold; 'position': some
   * by place, past the work budget
   */
  by: 'key' | 'content' | 'position';
  /** the earlier version's rows (1-based, sorted, once each) another matching reads differently */
  uncertain: number[];
  /** the column that paired the rows, when by key; `named` when the person chose it */
  key?: KeyColumn & { named: boolean };
  /**
   * the columns that could key the rows: a value in every record, all text or all whole numbers,
   * none twice, in both versions
   */
  keyable: (KeyColumn & { kind: 'text' | 'number' })[];
  /**
   * a column the person chose that does not key the rows, and why: one of the engine's reasons
   * (key-reasons.ts says each)
   */
  keyNotUsed: (KeyColumn & { why: KeyNotUsedReason }) | null;
}

function isRowNumber(value: unknown): value is number {
  return typeof value === 'number' && Number.isInteger(value) && value > 0;
}

function keyColumnOf(value: unknown): KeyColumn | null {
  if (typeof value !== 'object' || value === null) return null;
  const { column, header } = value as { column?: unknown; header?: unknown };
  if (!isRowNumber(column) || typeof header !== 'string') return null;
  return { column, header };
}

function keyOf(value: unknown): RowMatching['key'] | null {
  const column = keyColumnOf(value);
  const { named } = (value ?? {}) as { named?: unknown };
  return column && typeof named === 'boolean' ? { ...column, named } : null;
}

function keyableOf(value: unknown): RowMatching['keyable'][number] | null {
  const column = keyColumnOf(value);
  const { kind } = (value ?? {}) as { kind?: unknown };
  return column && (kind === 'text' || kind === 'number') ? { ...column, kind } : null;
}

function keyNotUsedOf(value: unknown): RowMatching['keyNotUsed'] {
  const column = keyColumnOf(value);
  const { why } = (value ?? {}) as { why?: unknown };
  return column && isKeyNotUsedReason(why) ? { ...column, why } : null;
}

export function rowMatchingOf(sheet: SheetDiff): RowMatching | null {
  // a sheet only one version has was matched with nothing
  if (sheet.status === 'added' || sheet.status === 'removed') return null;
  const field: unknown = sheet.rowMatching;
  if (typeof field !== 'object' || field === null) return null;
  const { by, uncertain, key, keyable, keyNotUsed } = field as Record<string, unknown>;
  if (by !== 'key' && by !== 'content' && by !== 'position') return null;
  if (!Array.isArray(uncertain) || !uncertain.every(isRowNumber)) return null;
  const matching: RowMatching = {
    by,
    uncertain: [...new Set(uncertain)].toSorted((a, b) => a - b),
    keyable: Array.isArray(keyable)
      ? keyable.map(keyableOf).filter((column) => column !== null)
      : [],
    keyNotUsed: keyNotUsedOf(keyNotUsed),
  };
  if (by !== 'key') return matching;
  // matched by a key that is not named: what it was cannot be said
  const named = keyOf(key);
  return named ? { ...matching, key: named } : null;
}

/** A column as the person knows it: by its heading, and where it is. */
export function columnName({ column, header }: KeyColumn): string {
  return header ? `${header} (column ${colLetters(column)})` : `column ${colLetters(column)}`;
}

/**
 * A record that changed place (the engine's `movedRows`): the earlier version's row `from` is
 * the later's `to`. The engine still lists it as a row removed at `from` and one added at
 * `to`, and counts it so; the page pairs the two.
 */
export interface MovedRow {
  from: number;
  to: number;
  /** some cell of it changed: `differing` names the earlier version's columns, when known */
  edited: boolean;
  differing: KeyColumn[];
}

/**
 * The sheet's moves, read defensively: an entry that is not whole is dropped, and so are both
 * entries that name one row twice (moved twice cannot both be true). None for a diff without them.
 */
export function movedRowsOf(sheet: SheetDiff): MovedRow[] {
  const field: unknown = (sheet as { movedRows?: unknown }).movedRows;
  if (!Array.isArray(field)) return [];
  const read = field.flatMap((entry: unknown): MovedRow[] => {
    if (typeof entry !== 'object' || entry === null) return [];
    const { from, to, edited, differing } = entry as Record<string, unknown>;
    if (!isRowNumber(from) || !isRowNumber(to) || typeof edited !== 'boolean') return [];
    const columns = Array.isArray(differing)
      ? differing.map(keyColumnOf).filter((column) => column !== null)
      : [];
    return [{ from, to, edited, differing: edited ? columns : [] }];
  });
  const once = (pick: (move: MovedRow) => number) => {
    const seen = new Map<number, number>();
    for (const move of read) seen.set(pick(move), (seen.get(pick(move)) ?? 0) + 1);
    return (move: MovedRow): boolean => seen.get(pick(move)) === 1;
  };
  const fromOnce = once((move) => move.from);
  const toOnce = once((move) => move.to);
  return read.filter((move) => fromOnce(move) && toOnce(move));
}
