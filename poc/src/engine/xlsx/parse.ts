import ExcelJS from 'exceljs';
import { cellKey, type CellModel, type CellValue, type SheetModel, type WorkbookModel } from './types';
import { dateToSerial, formatValue } from './values';

const VT = ExcelJS.ValueType;

export async function loadExcel(buf: Buffer | Uint8Array): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook();
  // ExcelJS typings want a Node Buffer
  await wb.xlsx.load(Buffer.from(buf) as unknown as ExcelJS.Buffer);
  return wb;
}

function toCellValue(raw: unknown, numFmt?: string): CellValue {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === 'number' || typeof raw === 'string' || typeof raw === 'boolean') return raw;
  if (raw instanceof Date) return { date: raw.toISOString() };
  if (typeof raw === 'object') {
    const o = raw as Record<string, unknown>;
    if ('error' in o) return { error: String(o.error) };
    if ('richText' in o && Array.isArray(o.richText)) return (o.richText as { text: string }[]).map((t) => t.text).join('');
    if ('text' in o && typeof o.text === 'string') return o.text;
    if ('result' in o) return toCellValue(o.result, numFmt);
  }
  return String(raw);
}

function styleKeyOf(cell: ExcelJS.Cell): string | undefined {
  const f = cell.font, fill = cell.fill as ExcelJS.FillPattern | undefined;
  const parts: string[] = [];
  if (f?.bold) parts.push('b');
  if (f?.italic) parts.push('i');
  if (f?.color?.argb) parts.push(`c${f.color.argb}`);
  if (fill?.type === 'pattern' && fill.fgColor?.argb) parts.push(`f${fill.fgColor.argb}`);
  return parts.length ? parts.join('|') : undefined;
}

export function sheetFromWorksheet(ws: ExcelJS.Worksheet): SheetModel {
  const cells: Record<string, CellModel> = {};
  let rowCount = 0, colCount = 0;
  ws.eachRow({ includeEmpty: false }, (row, r) => {
    row.eachCell({ includeEmpty: false }, (cell, c) => {
      if (cell.type === VT.Merge) return;
      const numFmt = cell.numFmt || undefined;
      let model: CellModel;
      if (cell.type === VT.Formula) {
        let formula = cell.formula;
        if (!formula) return;
        if (formula.startsWith('=')) formula = formula.slice(1);
        model = { r, c, formula, value: toCellValue(cell.result, numFmt), numFmt };
      } else {
        const value = toCellValue(cell.value, numFmt);
        if (value === null || value === '') {
          // keep styled-but-empty cells out of the model
          return;
        }
        model = { r, c, value, numFmt };
      }
      model.text = formatValue(model.value, numFmt);
      const sk = styleKeyOf(cell);
      if (sk) model.styleKey = sk;
      cells[cellKey(r, c)] = model;
      if (r > rowCount) rowCount = r;
      if (c > colCount) colCount = c;
    });
  });
  const colWidths: Record<number, number> = {};
  const cols = ws.columns ?? [];
  cols.forEach((col, i) => { if (col && col.width) colWidths[i + 1] = col.width; });
  const merges: string[] = (ws.model as { merges?: string[] }).merges ?? [];
  return {
    name: ws.name,
    hidden: ws.state !== 'visible' ? true : undefined,
    rowCount,
    colCount,
    cells,
    colWidths,
    merges: merges.length ? merges : undefined,
  };
}

export function modelFromWorkbook(wb: ExcelJS.Workbook): WorkbookModel {
  return { sheets: wb.worksheets.map(sheetFromWorksheet) };
}

export async function parseXlsx(buf: Buffer | Uint8Array): Promise<WorkbookModel> {
  return modelFromWorkbook(await loadExcel(buf));
}

/** Convert a model value to what we hand to calculation engines (dates -> serial numbers). */
export function rawForCalc(v: CellValue): number | string | boolean | null {
  if (v === null) return null;
  if (typeof v === 'object') {
    if ('date' in v) return dateToSerial(new Date(v.date));
    return null;
  }
  return v;
}
