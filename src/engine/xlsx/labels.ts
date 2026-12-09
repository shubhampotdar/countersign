/**
 * Human labels for cells, rows and columns, read from the sheet itself the
 * way a person would: the row's line item on the left ("Interest rate"), the
 * column's bold header above ("Year 3"). Change lists, conflicts, checks and
 * self-check messages all name cells this way.
 */
import { getCell, type CellModel, type SheetModel } from './types';

/** A text constant: what labels, titles and notes are made of. */
export function isTextCell(cell: CellModel | undefined): boolean {
  return !!cell && !cell.formula && typeof cell.value === 'string';
}

/** The first non-blank text constant in the row, left of `beforeCol` when given. */
export function rowLabel(sheet: SheetModel, r: number, beforeCol?: number): string | undefined {
  const lastCol = beforeCol ? beforeCol - 1 : sheet.colCount;
  for (let c = 1; c <= Math.max(lastCol, 1); c++) {
    const cell = getCell(sheet, r, c);
    if (cell && !cell.formula && typeof cell.value === 'string' && cell.value.trim())
      return cell.value.trim();
  }
  return undefined;
}

/** The nearest bold constant above row `beforeRow` (a header row), as displayed ("Year 3"). */
export function colLabel(sheet: SheetModel, c: number, beforeRow: number): string | undefined {
  for (let r = beforeRow - 1; r >= 1; r--) {
    const cell = getCell(sheet, r, c);
    if (!cell || cell.formula || cell.value === null || cell.value === '') continue;
    if (!(cell.styleKey ?? '').split('|').includes('b')) continue;
    if (typeof cell.value === 'string') return cell.value.trim();
    if (typeof cell.value === 'number') return (cell.text ?? String(cell.value)).trim();
  }
  return undefined;
}

/** "Row label · Column label", or whichever of the two exists. */
export function cellLabel(sheet: SheetModel, r: number, c: number): string | undefined {
  const row = rowLabel(sheet, r, c);
  const own = getCell(sheet, r, c);
  // the cell is the row's label itself (a tenant name, a line item): no column header needed
  if (row && own && isTextCell(own) && String(own.value).trim() === row) return row;
  const col = colLabel(sheet, c, r);
  return joinLabels(row, col);
}

/** Two labels joined with a middle dot, unless one is missing or they say the same thing. */
export function joinLabels(row: string | undefined, col: string | undefined): string | undefined {
  if (row && col && row !== col) return `${row} · ${col}`;
  return row ?? col;
}
