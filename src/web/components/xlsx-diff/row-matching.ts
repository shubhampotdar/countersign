/**
 * How a sheet's rows were matched between the two versions (R3, E5), as the engine reports it in
 * `SheetDiff.rowMatching`. Read defensively: the diff comes from the server, maybe saved before
 * the field (or a part of it), and one holding something else says nothing rather than something
 * wrong.
 */
import type { SheetDiff } from '../../../engine/browser';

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
   * a column the person chose that does not key the rows, and why: a value twice, a record with
   * nothing in it, nothing in it at all in one of the versions, or no value in both versions (so
   * it pairs no rows)
   */
  keyNotUsed: (KeyColumn & { why: 'repeats' | 'empty' | 'missing' | 'unmatched' }) | null;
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
  return column &&
    (why === 'repeats' || why === 'empty' || why === 'missing' || why === 'unmatched')
    ? { ...column, why }
    : null;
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
