/**
 * Which cell of the grid is in the Tab order, and which rows must stay drawn so that cell (and
 * the one with the focus) is never dropped when the view scrolls away from it.
 */
import { defaultRangeExtractor, type Range } from '@tanstack/react-virtual';
import type { AxisEntry } from '../../../engine/browser';
import { cellAt } from './axis';
import type { GridPosition } from './keyboard';

/** `at` if it is a cell of this sheet: a position kept from a wider sheet may not be. */
export function onSheet(
  at: GridPosition | null,
  rows: AxisEntry[],
  cols: AxisEntry[],
): GridPosition | null {
  if (!at || at.ri >= rows.length || at.ci >= cols.length) return null;
  return cellAt(rows[at.ri], cols[at.ci]) ? at : null;
}

/** The first cell at or below row `fromRi` (the first row in view), for Tab to land on. */
export function firstCellFrom(
  fromRi: number,
  rows: AxisEntry[],
  cols: AxisEntry[],
): GridPosition | null {
  for (let ri = Math.max(0, fromRi); ri < rows.length; ri++) {
    const ci = cols.findIndex((col) => cellAt(rows[ri], col));
    if (ci >= 0) return { ri, ci };
  }
  return null;
}

/** The rows the virtualiser would draw, and also `keep`, in order. */
export function rowsToDraw(range: Range, keep: (number | undefined)[]): number[] {
  const indexes = new Set(defaultRangeExtractor(range));
  for (const ri of keep) {
    if (ri !== undefined && ri >= 0 && ri < range.count) indexes.add(ri);
  }
  // sorts a fresh copy; toSorted is not in the ES2022 library the app is built against
  // oxlint-disable-next-line unicorn/no-array-sort
  return [...indexes].sort((a, b) => a - b);
}

/** One drawn row, or the empty space standing for rows that are not drawn. */
export type DrawnPart =
  | { kind: 'row'; index: number; key: string | number | bigint }
  | { kind: 'space'; key: string; height: number };

/** The drawn rows with the space for the undrawn ones between and around them. */
export function withSpaces(
  drawn: { index: number; key: string | number | bigint; start: number; end: number }[],
  top: number,
  total: number,
): DrawnPart[] {
  const parts: DrawnPart[] = [];
  let end = top;
  for (const item of drawn) {
    if (item.start > end)
      parts.push({ kind: 'space', key: `space-${item.index}`, height: item.start - end });
    parts.push({ kind: 'row', index: item.index, key: item.key });
    end = item.end;
  }
  if (total > end) parts.push({ kind: 'space', key: 'space-end', height: total - end });
  return parts;
}
