/** Lookups in the parsed workbooks the checks re-open after a merge or an edit. */
import { cellKey, type CellModel, type SheetModel, type WorkbookModel } from '../../src/engine';

export function sheetNamed(workbook: WorkbookModel, name: string): SheetModel {
  const sheet = workbook.sheets.find((candidate) => candidate.name === name);
  if (!sheet) throw new Error(`No sheet ${name}`);
  return sheet;
}

export function cellAt(sheet: SheetModel, r: number, c: number): CellModel {
  const cell = sheet.cells[cellKey(r, c)];
  if (!cell) throw new Error(`No cell at row ${r}, column ${c} of ${sheet.name}`);
  return cell;
}

/** The first cell of `sheet` that matches, described as `what` if there is none. */
export function findCell(
  sheet: SheetModel,
  matches: (cell: CellModel) => boolean,
  what: string,
): CellModel {
  const cell = Object.values(sheet.cells).find(matches);
  if (!cell) throw new Error(`No ${what} on ${sheet.name}`);
  return cell;
}
