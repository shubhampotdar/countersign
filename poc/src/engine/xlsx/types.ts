/**
 * Normalised, JSON-serialisable model of an .xlsx workbook.
 * Rows and columns are 1-based, like Excel.
 */

export type CellValue =
  | null
  | number
  | string
  | boolean
  | { error: string }
  | { date: string }; // ISO date string; stored as an Excel serial number in the file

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

export const cellKey = (r: number, c: number) => `${r}:${c}`;

export function getCell(sheet: SheetModel, r: number, c: number): CellModel | undefined {
  return sheet.cells[cellKey(r, c)];
}

export function isEmptyCell(cell: CellModel | undefined): boolean {
  if (!cell) return true;
  if (cell.formula) return false;
  return cell.value === null || cell.value === '';
}
