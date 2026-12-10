/**
 * The bookkeeping behind editing a workbook in the browser: what a cell shows in the formula bar,
 * how inserting or deleting a row moves cells and typed input, and the edits sent on save.
 */
import type { CellEdit, CellModel, SheetModel, WorkbookModel } from '../../../engine/browser';
import { a1, cellKey } from '../../components/sheet-grid/addresses';

export type RowEdit = Extract<CellEdit, { row: number }>;
/** Typed cell input by sheet name, then by cell key. */
export type TypedCells = Readonly<Record<string, Readonly<Record<string, string>>>>;

/** Percentages are shown to six decimal places: enough for any typed rate, without float noise. */
const PERCENT_PRECISION = 1e6;
/** The date part of an ISO timestamp. */
const ISO_DATE_LENGTH = 10;

/** What to show in the formula bar for a cell: its formula, or its value as someone would type it. */
export function rawInput(cell: CellModel | undefined): string {
  if (!cell) return '';
  if (cell.formula) return `=${cell.formula}`;
  const value = cell.value;
  if (value === null) return '';
  if (typeof value === 'object') {
    return 'date' in value ? value.date.slice(0, ISO_DATE_LENGTH) : value.error;
  }
  if (typeof value === 'number' && cell.numFmt?.includes('%')) {
    return `${Math.round(value * (100 * PERCENT_PRECISION)) / PERCENT_PRECISION}%`;
  }
  return String(value);
}

function parseCellKey(key: string): { r: number; c: number } {
  const [r, c] = key.split(':').map(Number);
  return { r, c };
}

/**
 * Where a row ends up when a row is inserted (delta 1) or deleted (delta -1)
 * at `at`, as Excel moves it; null for the deleted row itself.
 */
export function shiftedRow(row: number, at: number, delta: 1 | -1): number | null {
  if (delta === -1 && row === at) return null;
  // an insertion pushes the row at `at` down; a deletion pulls up the rows below it
  const firstMoved = delta === -1 ? at + 1 : at;
  return row >= firstMoved ? row + delta : row;
}

export function shiftSheet(sheet: SheetModel, at: number, delta: 1 | -1): SheetModel {
  const cells: Record<string, CellModel> = {};
  for (const cell of Object.values(sheet.cells)) {
    const row = shiftedRow(cell.r, at, delta);
    if (row !== null) cells[cellKey(row, cell.c)] = { ...cell, r: row };
  }
  return { ...sheet, cells, rowCount: sheet.rowCount + delta };
}

export function shiftTyped(
  typed: Readonly<Record<string, string>>,
  at: number,
  delta: 1 | -1,
): Record<string, string> {
  const shifted: Record<string, string> = {};
  for (const [key, input] of Object.entries(typed)) {
    const { r, c } = parseCellKey(key);
    const row = shiftedRow(r, at, delta);
    if (row !== null) shifted[cellKey(row, c)] = input;
  }
  return shifted;
}

/** The workbook's sheets as editable copies, so edits never touch the fetched model. */
export function copySheets(model: WorkbookModel): SheetModel[] {
  return model.sheets.map((sheet) => ({ ...sheet, cells: { ...sheet.cells } }));
}

export function cellEdits(typed: TypedCells, rowEdits: RowEdit[]): CellEdit[] {
  const edits: CellEdit[] = [...rowEdits];
  for (const [sheet, cells] of Object.entries(typed)) {
    for (const [key, input] of Object.entries(cells)) {
      const { r, c } = parseCellKey(key);
      edits.push({ kind: 'set', sheet, addr: a1(r, c), input });
    }
  }
  return edits;
}

/** The sheets with `rowEdits` made on them again, in order: how kept edits are shown once more. */
export function replayRows(sheets: SheetModel[], rowEdits: readonly RowEdit[]): SheetModel[] {
  return rowEdits.reduce(
    (all, edit) =>
      all.map((s) =>
        s.name === edit.sheet ? shiftSheet(s, edit.row, edit.kind === 'insertRow' ? 1 : -1) : s,
      ),
    sheets,
  );
}
