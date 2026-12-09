/**
 * .xlsx -> WorkbookModel, through ExcelJS. Only what the diff and the merge
 * compare is kept: values, formulas, number formats, a fingerprint of the
 * visual style, column widths and merged ranges.
 */
import ExcelJS from 'exceljs';
import { checkArchive } from '../common/archive';
import { InvalidFileError } from '../common/errors';
import { limitsOf, type Limits, type ReadOptions } from '../common/limits';
import { WORKBOOK_PART, workbookSizeCheck } from './size-check';
import {
  cellKey,
  type CellModel,
  type CellValue,
  type SheetModel,
  type WorkbookModel,
} from './types';
import { formatValue } from './values';

/** Load a workbook with ExcelJS, once the archive and what it declares are within the limits. */
export async function loadExcel(
  buf: Buffer | Uint8Array,
  limits: Limits,
): Promise<ExcelJS.Workbook> {
  const entries = checkArchive(buf, limits, workbookSizeCheck(limits));
  if (!entries.some((entry) => entry.name === WORKBOOK_PART))
    throw new InvalidFileError('wrong-kind', 'This file is not an Excel workbook.');
  const workbook = new ExcelJS.Workbook();
  try {
    // ExcelJS declares its own Buffer type, narrower than Node's
    await workbook.xlsx.load(Buffer.from(buf) as unknown as ExcelJS.Buffer);
  } catch (error) {
    throw new InvalidFileError(
      'damaged',
      'The workbook cannot be read. It may be damaged, or written by a program that does not follow the format.',
      { cause: error },
    );
  }
  return workbook;
}

function toCellValue(raw: unknown): CellValue {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === 'number' || typeof raw === 'string' || typeof raw === 'boolean') return raw;
  if (raw instanceof Date) return { date: raw.toISOString() };
  if (typeof raw === 'object') {
    const value = raw as Record<string, unknown>;
    if ('error' in value) return { error: String(value.error) };
    if ('richText' in value && Array.isArray(value.richText))
      return (value.richText as { text: string }[]).map((run) => run.text).join('');
    if ('text' in value && typeof value.text === 'string') return value.text;
    if ('result' in value) return toCellValue(value.result);
  }
  return String(raw);
}

/** Bold, italic, font colour and fill: the formatting a reviewer notices when it changes. */
function styleKeyOf(cell: ExcelJS.Cell): string | undefined {
  const font = cell.font;
  const fill = cell.fill as ExcelJS.FillPattern | undefined;
  const parts: string[] = [];
  if (font?.bold) parts.push('b');
  if (font?.italic) parts.push('i');
  if (font?.color?.argb) parts.push(`c${font.color.argb}`);
  if (fill?.type === 'pattern' && fill.fgColor?.argb) parts.push(`f${fill.fgColor.argb}`);
  return parts.length ? parts.join('|') : undefined;
}

function sheetFromWorksheet(ws: ExcelJS.Worksheet): SheetModel {
  const cells: Record<string, CellModel> = {};
  let rowCount = 0;
  let colCount = 0;
  ws.eachRow({ includeEmpty: false }, (row, r) => {
    row.eachCell({ includeEmpty: false }, (cell, c) => {
      if (cell.type === ExcelJS.ValueType.Merge) return;
      const numFmt = cell.numFmt || undefined;
      let model: CellModel;
      if (cell.type === ExcelJS.ValueType.Formula) {
        let formula = cell.formula;
        if (!formula) return;
        if (formula.startsWith('=')) formula = formula.slice(1);
        model = { r, c, formula, value: toCellValue(cell.result), numFmt };
      } else {
        const value = toCellValue(cell.value);
        // styled but empty cells stay out of the model
        if (value === null || value === '') return;
        model = { r, c, value, numFmt };
      }
      model.text = formatValue(model.value, numFmt);
      const styleKey = styleKeyOf(cell);
      if (styleKey) model.styleKey = styleKey;
      cells[cellKey(r, c)] = model;
      if (r > rowCount) rowCount = r;
      if (c > colCount) colCount = c;
    });
  });
  const colWidths: Record<number, number> = {};
  for (const [i, col] of (ws.columns ?? []).entries()) if (col?.width) colWidths[i + 1] = col.width;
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

export function modelFromWorkbook(workbook: ExcelJS.Workbook): WorkbookModel {
  return { sheets: workbook.worksheets.map(sheetFromWorksheet) };
}

export async function parseXlsx(
  buf: Buffer | Uint8Array,
  options?: ReadOptions,
): Promise<WorkbookModel> {
  return modelFromWorkbook(await loadExcel(buf, limitsOf(options)));
}
