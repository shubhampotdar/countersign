/**
 * A range of cells chosen in the grid, from the cell it was widened from (the anchor) to the cell
 * selected now, and that range as text to copy: tab-separated rows, as a spreadsheet pastes them.
 */
import type { AxisEntry } from '../../../engine/browser';
import { cellKey, type Selection } from './addresses';
import { cellAt } from './axis';
import type { CellLayers } from './GridCell';
import type { GridPosition } from './keyboard';

/** More than this many cells are not copied at once (a range across a whole wide sheet). */
export const COPY_CELLS_MOST = 20_000;

export interface GridRange {
  /** first and last row and column, by their places in the grid */
  top: number;
  bottom: number;
  left: number;
  right: number;
}

export function rangeOf(anchor: GridPosition, at: GridPosition): GridRange {
  return {
    top: Math.min(anchor.ri, at.ri),
    bottom: Math.max(anchor.ri, at.ri),
    left: Math.min(anchor.ci, at.ci),
    right: Math.max(anchor.ci, at.ci),
  };
}

export function inGridRange(range: GridRange | null, ri: number, ci: number): boolean {
  return (
    range !== null && ri >= range.top && ri <= range.bottom && ci >= range.left && ci <= range.right
  );
}

export function rangeSize(range: GridRange): number {
  return (range.bottom - range.top + 1) * (range.right - range.left + 1);
}

/** The cells of a range, row by row: null where a deleted row meets an inserted column. */
export function rangeCells(
  rows: AxisEntry[],
  cols: AxisEntry[],
  range: GridRange,
): (Selection | null)[][] {
  const out: (Selection | null)[][] = [];
  for (let ri = range.top; ri <= range.bottom; ri += 1) {
    const line: (Selection | null)[] = [];
    for (let ci = range.left; ci <= range.right; ci += 1) line.push(cellAt(rows[ri], cols[ci]));
    out.push(line);
  }
  return out;
}

/** A cell's text as a spreadsheet reads it back: quoted when it holds a tab, a line break or a quote. */
function field(text: string): string {
  return /[\t\n\r"]/.test(text) ? `"${text.replaceAll('"', '""')}"` : text;
}

/** The cells as tab-separated rows, each as the grid shows it (an edit typed but not saved, too). */
export function rangeText(cells: (Selection | null)[][], layers: CellLayers): string {
  return cells
    .map((line) =>
      line
        .map((at) => {
          if (!at) return '';
          const key = cellKey(at.r, at.c);
          const edited = at.side === 'new' ? layers.edited?.get(key) : undefined;
          const sheet = at.side === 'old' ? layers.before : layers.after;
          return field(edited ?? sheet?.cells[key]?.text ?? '');
        })
        .join('\t'),
    )
    .join('\n');
}
