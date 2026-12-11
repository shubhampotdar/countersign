/** Rows and columns as the grid lays them out: keys, labels, tints, widths, and the cell where two meet. */
import type { AxisEntry, SheetModel } from '../../../engine/browser';
import { T } from '../../../shared/glossary';
import type { Selection } from './addresses';

/** Every entry exists on at least one side; old and new numbers are each used once per axis. */
export function axisKey(entry: AxisEntry): string {
  return `${entry.old ?? '-'}:${entry.new ?? '-'}`;
}

export function axisNumber(entry: AxisEntry): number {
  return entry.new ?? entry.old ?? 0;
}

/** The tint of an inserted or deleted column header. */
export function columnClass(status: AxisEntry['status']): string {
  if (status === 'inserted') return 'k-ins';
  if (status === 'deleted') return 'k-del';
  return '';
}

/** The tint of an inserted or deleted row. */
export function rowClass(status: AxisEntry['status']): string {
  if (status === 'inserted') return 'r-ins';
  if (status === 'deleted') return 'r-del';
  return '';
}

/**
 * What to call a row or column that is not the same in both versions. A line holding something
 * past the end of the earlier version's data was added at the end, not inserted between others:
 * nothing after it moved (the engine marks it `atEnd`).
 */
export function axisTitle(entry: AxisEntry, axis: 'r' | 'c'): string | undefined {
  const row = axis === 'r';
  if (entry.status === 'inserted') {
    if (entry.atEnd) return row ? T.rowAdded : T.colAdded;
    return row ? T.rowInserted : T.colInserted;
  }
  if (entry.status === 'deleted') return row ? 'Row deleted (shown as it was)' : T.colDeleted;
  return undefined;
}

/** The short tag in a changed line's header: "inserted", "added at the end", "deleted". */
export function axisTag(entry: AxisEntry): string | undefined {
  if (entry.status === 'inserted') return entry.atEnd ? 'added at the end' : 'inserted';
  if (entry.status === 'deleted') return 'deleted';
  return undefined;
}

/** Whether the selected cell is in this row (axis 'r') or column (axis 'c'). */
export function isSelectedAxis(
  entry: AxisEntry,
  selected: Selection | null | undefined,
  axis: 'r' | 'c',
): boolean {
  if (!selected) return false;
  const index = selected[axis];
  if (selected.side === 'new') return entry.new === index;
  return entry.old === index && entry.new === null;
}

/** Roughly the width of one character of Excel's default font, in CSS pixels. */
const PX_PER_CHAR = 7.2;
/** Excel's default column width, in characters. */
const DEFAULT_COL_CHARS = 10;
const COL_PADDING_PX = 8;
const MIN_COL_PX = 48;
const MAX_COL_PX = 360;
/** The row-number column; wider when rows were inserted or deleted, to fit the "inserted" tag. */
export const ROW_HEADER_PX = 44;
export const ROW_HEADER_WITH_TAG_PX = 104;

export function columnWidth(entry: AxisEntry, before?: SheetModel, after?: SheetModel): number {
  const newWidth = entry.new ? after?.colWidths?.[entry.new] : undefined;
  const oldWidth = entry.old ? before?.colWidths?.[entry.old] : undefined;
  const chars = newWidth || oldWidth || DEFAULT_COL_CHARS;
  return Math.max(
    MIN_COL_PX,
    Math.min(MAX_COL_PX, Math.round(chars * PX_PER_CHAR + COL_PADDING_PX)),
  );
}

/**
 * The cell where a row and a column meet. A cell in a deleted row or column only exists in the
 * old sheet, so it is addressed there; null where a deleted row meets an inserted column, which
 * exists on neither side.
 */
export function cellAt(rowEntry: AxisEntry, colEntry: AxisEntry): Selection | null {
  const useOld = rowEntry.new === null || colEntry.new === null;
  const r = useOld ? rowEntry.old : rowEntry.new;
  const c = useOld ? colEntry.old : colEntry.new;
  if (r === null || c === null) return null;
  return { r, c, side: useOld ? 'old' : 'new' };
}

/** Where a row or column number of one side sits on an axis; -1 when it is not there. */
export function indexOnAxis(axis: AxisEntry[], n: number, side: Selection['side']): number {
  // old and new numbers are each used once per axis
  return axis.findIndex((entry) => (side === 'new' ? entry.new : entry.old) === n);
}
