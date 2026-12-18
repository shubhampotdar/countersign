/**
 * A sheet drawn from windows (R5): the page asks the server for the tiles of rows and columns
 * in view and merges each answer into one sparse sheet model, which fills as the view moves.
 * The grid and the cell details read it as they read a whole sheet: a cell not yet loaded is
 * simply not there yet.
 */
import type { SheetModel } from '../../../engine/browser';
import type { SheetWindow } from '../../../shared/api/versions';

/** A tile's rows and columns: the server's default window, well inside its bounds. */
export const TILE_ROWS = 100;
export const TILE_COLS = 50;

/** Row or column numbers, counted from 1, first and last included. */
export interface Span {
  from: number;
  to: number;
}

export interface Tile {
  /** the tile's first row and column */
  row: number;
  col: number;
}

export function tileKey(tile: Tile): string {
  return `${tile.row}:${tile.col}`;
}

/** The first line of the tile a line falls in. */
function tileStart(line: number, size: number): number {
  return Math.floor((line - 1) / size) * size + 1;
}

/**
 * The tiles covering the rows and columns in view, up to the sheet's size once it is known
 * (past its end there is nothing to load). Nearest the top-left first.
 */
export function tilesFor(
  rows: Span,
  cols: Span,
  size?: { rowCount: number; colCount: number },
): Tile[] {
  const lastRow = size ? Math.min(rows.to, Math.max(size.rowCount, 1)) : rows.to;
  const lastCol = size ? Math.min(cols.to, Math.max(size.colCount, 1)) : cols.to;
  const tiles: Tile[] = [];
  for (let row = tileStart(rows.from, TILE_ROWS); row <= lastRow; row += TILE_ROWS) {
    for (let col = tileStart(cols.from, TILE_COLS); col <= lastCol; col += TILE_COLS) {
      tiles.push({ row, col });
    }
  }
  return tiles;
}

/**
 * A sheet drawn from windows, with the cells (keyed `${r}:${c}`) whose text the windows cut to
 * TEXT_SHOWN: what is drawn of those is not all of them, so a copy reads each one whole first.
 */
export type WindowedSheetModel = SheetModel & { cut?: ReadonlySet<string> };

/** The sheet with one more window's cells, widths, merges, notes and cut cells in it. */
export function withWindow(
  sheet: WindowedSheetModel | undefined,
  answer: SheetWindow,
): WindowedSheetModel {
  const cells = { ...sheet?.cells };
  const cut =
    sheet?.cut || answer.clippedCells?.length
      ? new Set([...(sheet?.cut ?? []), ...(answer.clippedCells ?? [])])
      : undefined;
  for (const cell of answer.cells) cells[`${cell.r}:${cell.c}`] = cell;
  const colWidths: Record<number, number> = { ...sheet?.colWidths };
  for (const [col, width] of Object.entries(answer.sheet.colWidths)) colWidths[Number(col)] = width;
  const { name, rowCount, colCount, hidden, state } = answer.sheet;
  return {
    name,
    rowCount,
    colCount,
    ...(hidden === undefined ? {} : { hidden }),
    ...(state === undefined ? {} : { state }),
    cells,
    colWidths,
    merges: [...new Set([...(sheet?.merges ?? []), ...answer.sheet.merges])],
    notes: { ...sheet?.notes, ...answer.notes },
    noteAuthors: { ...sheet?.noteAuthors, ...answer.noteAuthors },
    ...(cut ? { cut } : {}),
  };
}

/** The tile a cell falls in. */
export function tileOf(r: number, c: number): Tile {
  return { row: tileStart(r, TILE_ROWS), col: tileStart(c, TILE_COLS) };
}
