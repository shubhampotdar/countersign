/**
 * Recompute cached values of formula cells with HyperFormula.
 *
 * LICENSE NOTE: HyperFormula is dual-licensed GPLv3 / commercial. This project
 * uses the GPLv3 key. A commercial product must buy a licence or swap this
 * module for another engine (the rest of the engine does not depend on it).
 */
import { DetailedCellError, HyperFormula, type RawCellContent, type Sheets } from 'hyperformula';
import { must } from '../common/must';
import type { CellValue, WorkbookModel } from './types';
import { dateToSerial, formatValue, isError } from './values';

export interface RecalcResult {
  model: WorkbookModel;
  /** Number of formula cells whose value changed. */
  changed: number;
}

/** A model value as HyperFormula reads it: dates as serial numbers. */
function calcValue(value: CellValue): number | string | boolean | null {
  if (value === null) return null;
  if (typeof value === 'object') return 'date' in value ? dateToSerial(new Date(value.date)) : null;
  return value;
}

function toHyperFormula(cell: { formula?: string; value: CellValue }): RawCellContent {
  if (cell.formula) return '=' + cell.formula;
  const raw = calcValue(cell.value);
  // a leading apostrophe keeps text that looks like a number or a formula as text
  if (typeof raw === 'string') return "'" + raw;
  return raw;
}

/**
 * Returns a new model with formula values recomputed. If the engine cannot
 * evaluate a function (#NAME?) the previous cached value is kept; files we write
 * are also flagged so Excel recalculates fully on open.
 */
export function recalcModel(model: WorkbookModel): RecalcResult {
  const sheets: Sheets = {};
  for (const sheet of model.sheets) {
    const grid: RawCellContent[][] = [];
    for (let r = 0; r < sheet.rowCount; r++)
      grid.push(Array.from({ length: sheet.colCount }, () => null));
    for (const cell of Object.values(sheet.cells))
      grid[cell.r - 1][cell.c - 1] = toHyperFormula(cell);
    sheets[sheet.name] = grid;
  }
  const hf = HyperFormula.buildFromSheets(sheets, { licenseKey: 'gpl-v3', useColumnIndex: false });
  let changed = 0;
  const out: WorkbookModel = { sheets: [] };
  for (const sheet of model.sheets) {
    const sheetId = must(hf.getSheetId(sheet.name), `HyperFormula sheet for “${sheet.name}”`);
    const cells = { ...sheet.cells };
    for (const [key, cell] of Object.entries(sheet.cells)) {
      if (!cell.formula) continue;
      const computed = hf.getCellValue({ sheet: sheetId, row: cell.r - 1, col: cell.c - 1 });
      let value: CellValue;
      if (computed instanceof DetailedCellError) value = { error: computed.value };
      // Excel shows 0 for a formula pointing at an empty cell
      else if (computed === null || computed === undefined) value = 0;
      else value = computed;
      // a function HyperFormula does not implement: keep the value Excel cached
      if (isError(value) && value.error === '#NAME?' && !isError(cell.value)) value = cell.value;
      if (JSON.stringify(value) !== JSON.stringify(cell.value)) changed++;
      cells[key] = { ...cell, value, text: formatValue(value, cell.numFmt) };
    }
    out.sheets.push({ ...sheet, cells });
  }
  hf.destroy();
  return { model: out, changed };
}
