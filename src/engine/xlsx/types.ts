/**
 * Normalised, JSON-serialisable model of an .xlsx workbook.
 * Rows and columns are 1-based, like Excel.
 */

/** A constant or a cached formula result. Dates are ISO strings; the file stores them as Excel serial numbers. */
export type CellValue = null | number | string | boolean | { error: string } | { date: string };

export interface CellModel {
  r: number;
  c: number;
  /** Formula text without the leading "=" (undefined for constant cells). */
  formula?: string;
  /** Constant value, or cached result for formula cells. */
  value: CellValue;
  /** Excel number format code, e.g. '#,##0.00' or '0.0%'. */
  numFmt?: string;
  /** Display text (value formatted with numFmt). Filled by the parser. */
  text?: string;
  /** Short fingerprint of visual style (font/fill/border/alignment), used for format-change detection. */
  styleKey?: string;
}

export interface SheetModel {
  name: string;
  hidden?: boolean;
  rowCount: number;
  colCount: number;
  /** Keyed by `${r}:${c}` */
  cells: Record<string, CellModel>;
  colWidths?: Record<number, number>;
  merges?: string[];
}

export interface WorkbookModel {
  sheets: SheetModel[];
}

export const cellKey = (r: number, c: number): string => `${r}:${c}`;

/** A sheet's cells grouped by row and by column, built once for questions asked many times. */
export interface SheetLines {
  rows: Map<number, CellModel[]>;
  cols: Map<number, CellModel[]>;
}

function addTo(map: Map<number, CellModel[]>, at: number, cell: CellModel): void {
  const list = map.get(at);
  if (list) list.push(cell);
  else map.set(at, [cell]);
}

export function linesOf(sheet: SheetModel): SheetLines {
  const lines: SheetLines = { rows: new Map(), cols: new Map() };
  for (const cell of Object.values(sheet.cells)) {
    addTo(lines.rows, cell.r, cell);
    addTo(lines.cols, cell.c, cell);
  }
  return lines;
}

const orderedLines = new WeakMap<SheetModel, SheetLines>();

/**
 * A sheet's cells by row and by column, each line in position order, built
 * once per sheet. For questions about a line, which would otherwise walk
 * every position of it: a row reaching column XFD has 16,384. The sheet must
 * not change after the first call, as models read from a file never do.
 */
export function orderedLinesOf(sheet: SheetModel): SheetLines {
  let lines = orderedLines.get(sheet);
  if (!lines) {
    lines = linesOf(sheet);
    for (const row of lines.rows.values()) row.sort((x, y) => x.c - y.c);
    for (const col of lines.cols.values()) col.sort((x, y) => x.r - y.r);
    orderedLines.set(sheet, lines);
  }
  return lines;
}

/** The cells of one row or column, in position order. */
export function cellsOnLine(sheet: SheetModel, axis: 'row' | 'col', index: number): CellModel[] {
  const lines = orderedLinesOf(sheet);
  return (axis === 'row' ? lines.rows : lines.cols).get(index) ?? [];
}

/** A cell somewhere in a workbook. */
export interface Pos {
  sheet: string;
  r: number;
  c: number;
}

/** A cell's key across sheets: `sheet|r|c`, the sheet lower-cased as Excel ignores its case. */
export function positionKey(sheet: string, r: number, c: number): string {
  return `${sheet.toLowerCase()}|${r}|${c}`;
}

/** The row and column of a key made by `cellKey`. */
export function splitCellKey(key: string): { r: number; c: number } {
  const colon = key.indexOf(':');
  return { r: Number(key.slice(0, colon)), c: Number(key.slice(colon + 1)) };
}

export function getCell(sheet: SheetModel, r: number, c: number): CellModel | undefined {
  return sheet.cells[cellKey(r, c)];
}

/** No formula and no value: Excel shows nothing, so neither does a diff or a merge. */
export function isEmptyCell(cell: Pick<CellModel, 'formula' | 'value'> | undefined): boolean {
  if (!cell) return true;
  if (cell.formula) return false;
  return cell.value === null || cell.value === '';
}
