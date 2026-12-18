/**
 * What-if data tables (Data > What-If Analysis > Data Table). Excel keeps one
 * as `<f t="dataTable" ref="B3:B4" r1="A1" .../>` on the table's first cell,
 * and its results as plain values in the rest of the range; ExcelJS drops the
 * first cell and sees the rest as constants. Each cell of the range is read
 * here as Excel shows it, `=TABLE(row input, column input)`, with the value
 * Excel stored. The engine cannot compute TABLE, so a change anywhere marks
 * the table's cells not recalculated (recalc.ts), and the writers carry the
 * table as it is written.
 */
import type { Package } from '../common/archive';
import type { Limits } from '../common/limits';
import { parseRange } from './a1';
import { workbookParts } from './items-read';
import { WorksheetText, type XmlCell } from './sheet-xml';
import { cellKey, type CellValue, type WorkbookModel } from './types';
import { formatValue } from './values';
import { decodeOoxmlText } from './ooxml-text';

/** The formula Excel shows for each cell of a data table. */
export function tableFormula(cell: XmlCell): string {
  const r1 = cell.formulaAttribute('r1') ?? '';
  const r2 = cell.formulaAttribute('r2') ?? '';
  if (cell.formulaAttribute('dt2D') === '1') return `TABLE(${r1},${r2})`;
  return cell.formulaAttribute('dtr') === '1' ? `TABLE(${r1},)` : `TABLE(,${r1})`;
}

/** The value a cell's <v> holds, as the model keeps values; null when it is a shared string (read by ExcelJS). */
function cachedValue(cell: XmlCell): CellValue {
  const { type, text } = cell.cached;
  if (text === '') return null;
  switch (type ?? 'n') {
    case 'n': {
      const n = Number(text);
      return Number.isFinite(n) ? n : null;
    }
    case 'b':
      return text === '1';
    case 'e':
      return { error: text };
    case 'str':
    case 'inlineStr':
      return decodeOoxmlText(text);
    default:
      return null;
  }
}

/** Put each data table of the workbook into its sheet's cells. */
export function addDataTables(model: WorkbookModel, pkg: Package, limits: Limits): void {
  const parts = workbookParts(pkg, limits);
  if (!parts) return;
  for (const sheet of model.sheets) {
    const path = parts.sheets.get(sheet.name);
    const xml = path === undefined ? undefined : pkg.text(path);
    if (!xml?.includes('dataTable')) continue;
    for (const row of new WorksheetText(xml, limits.depth).rows() ?? [])
      for (const cell of row.cells) {
        if (cell.formula?.type !== 'dataTable' || cell.formula.ref === undefined) continue;
        const range = parseRange(cell.formula.ref);
        if (!range) continue;
        const formula = tableFormula(cell);
        for (let r = range.r1; r <= range.r2; r++)
          for (let c = range.c1; c <= range.c2; c++) {
            const key = cellKey(r, c);
            const existing = sheet.cells[key];
            const value =
              existing?.value ?? (r === cell.r && c === cell.c ? cachedValue(cell) : null);
            const text = existing?.text ?? formatValue(value, existing?.numFmt);
            sheet.cells[key] = { ...existing, r, c, formula, value, text };
            sheet.rowCount = Math.max(sheet.rowCount, r);
            sheet.colCount = Math.max(sheet.colCount, c);
          }
      }
  }
}
