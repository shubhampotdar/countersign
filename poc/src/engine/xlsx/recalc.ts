/**
 * Recompute cached values of formula cells with HyperFormula.
 *
 * LICENSE NOTE: HyperFormula is dual-licensed GPLv3 / commercial. This POC uses
 * the GPLv3 key. A commercial product must buy a licence or swap this module
 * for another engine (the rest of the engine does not depend on it).
 */
import { HyperFormula, DetailedCellError } from 'hyperformula';
import { cellKey, type CellValue, type WorkbookModel } from './types';
import { rawForCalc } from './parse';
import { formatValue, isError } from './values';

function toHf(cell: { formula?: string; value: CellValue }): unknown {
  if (cell.formula) return '=' + cell.formula;
  const raw = rawForCalc(cell.value);
  if (typeof raw === 'string') return "'" + raw; // force text
  return raw;
}

export interface RecalcResult {
  model: WorkbookModel;
  /** Number of formula cells whose value changed. */
  changed: number;
}

/**
 * Returns a new model with formula values recomputed. If the engine cannot
 * evaluate a function (#NAME?) the previous cached value is kept; files we write
 * are also flagged so Excel recalculates fully on open.
 */
export function recalcModel(model: WorkbookModel): RecalcResult {
  const sheetsData: Record<string, unknown[][]> = {};
  for (const s of model.sheets) {
    const data: unknown[][] = [];
    for (let r = 0; r < s.rowCount; r++) data.push(new Array(s.colCount).fill(null));
    for (const cell of Object.values(s.cells)) data[cell.r - 1][cell.c - 1] = toHf(cell);
    sheetsData[s.name] = data;
  }
  const hf = HyperFormula.buildFromSheets(sheetsData as never, {
    licenseKey: 'gpl-v3',
    useColumnIndex: false,
  });
  let changed = 0;
  const out: WorkbookModel = { sheets: [] };
  for (const s of model.sheets) {
    const sheetId = hf.getSheetId(s.name)!;
    const cells = { ...s.cells };
    for (const [k, cell] of Object.entries(s.cells)) {
      if (!cell.formula) continue;
      const v = hf.getCellValue({ sheet: sheetId, row: cell.r - 1, col: cell.c - 1 });
      let value: CellValue;
      if (v instanceof DetailedCellError) value = { error: v.value };
      else if (v === null || v === undefined) value = 0; // Excel shows 0 for a formula pointing at an empty cell
      else value = v as CellValue;
      if (isError(value) && value.error === '#NAME?' && !isError(cell.value)) value = cell.value; // unsupported function
      if (JSON.stringify(value) !== JSON.stringify(cell.value)) changed++;
      cells[k] = { ...cell, value, text: formatValue(value, cell.numFmt) };
    }
    out.sheets.push({ ...s, cells });
  }
  hf.destroy();
  return { model: out, changed };
}

export { cellKey };
