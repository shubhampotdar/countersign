/**
 * .xlsx -> WorkbookModel, through ExcelJS. Only what the diff and the merge
 * compare is kept: values, formulas, number formats, a fingerprint of the
 * visual style, column widths and merged ranges.
 */
import ExcelJS from 'exceljs';
import { Package, readPackage, XML_PART } from '../common/archive';
import { InvalidFileError } from '../common/errors';
import { DEFAULT_LIMITS, limitsOf, type Limits, type ReadOptions } from '../common/limits';
import { TextCount } from '../common/text-count';
import { WORKBOOK_PART, workbookSizeCheck } from './size-check';
import {
  cellKey,
  type CellModel,
  type CellValue,
  type SheetModel,
  type WorkbookModel,
} from './types';
import { addItems } from './items-read';
import { formatValue } from './values';
import { oneAtATime } from '../common/one-at-a-time';
import { partInventory } from './parts';

/** Packages read with the workbook profile, the only ones ExcelJS may be given. */
const workbookPackages = new WeakSet<Package>();

/** Read a workbook's package once: every limit on what it declares is checked here. */
export function readWorkbook(buf: Uint8Array, limits: Limits): Package {
  const pkg = readPackage(buf, limits, workbookSizeCheck(limits));
  if (!pkg.has(WORKBOOK_PART))
    throw new InvalidFileError('wrong-kind', 'This file is not an Excel workbook.');
  workbookPackages.add(pkg);
  return pkg;
}

/**
 * What a workbook is loaded for: its model only, or to be written out again,
 * when its images and other binary parts must come along.
 */
export type LoadPurpose = 'model' | 'rewrite';

/**
 * Whether ExcelJS is given a part. It reads every part whose name contains
 * `.xml`, `.rels` or `.vml` anywhere (its patterns are not anchored), so a part
 * named that way that is not an XML part the scan read is left out. Binary
 * parts (images, embedded files) are given only to a workbook that will be
 * written out: ExcelJS keeps a copy of each, which a model has no use for.
 */
function givenToExcelJs(purpose: LoadPurpose): (name: string) => boolean {
  return purpose === 'model'
    ? (name) => XML_PART.test(name)
    : (name) => XML_PART.test(name) || !/\.(xml|rels|vml)/i.test(name);
}

/**
 * Load a workbook with ExcelJS from its verified package (or from bytes, read
 * here). ExcelJS is given a stored archive written from the verified parts,
 * never the uploaded bytes.
 */
export async function loadExcel(
  source: Uint8Array | Package,
  limits: Limits,
  purpose: LoadPurpose = 'rewrite',
): Promise<ExcelJS.Workbook> {
  const pkg = source instanceof Package ? source : readWorkbook(source, limits);
  if (!workbookPackages.has(pkg)) throw new Error('loadExcel needs a package read by readWorkbook');
  const workbook = new ExcelJS.Workbook();
  try {
    // ExcelJS declares its own Buffer type, narrower than Node's
    await workbook.xlsx.load(pkg.archive(givenToExcelJs(purpose)) as unknown as ExcelJS.Buffer);
  } catch {
    // ExcelJS's own message can quote the file, so it is not passed on
    throw new InvalidFileError(
      'damaged',
      'The workbook cannot be read. It may be damaged, or written by a program that does not follow the format.',
    );
  }
  return workbook;
}

/** Rich text joined once per shared string, not once per cell that shows it. */
const joinedRichText = new WeakMap<object, string>();

function richTextOf(runs: { text: string }[]): string {
  let text = joinedRichText.get(runs);
  if (text === undefined) {
    text = runs.map((run) => run.text).join('');
    joinedRichText.set(runs, text);
  }
  return text;
}

function toCellValue(raw: unknown): CellValue {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === 'number' || typeof raw === 'string' || typeof raw === 'boolean') return raw;
  if (raw instanceof Date) return { date: raw.toISOString() };
  if (typeof raw === 'object') {
    const value = raw as Record<string, unknown>;
    if ('error' in value) return { error: String(value.error) };
    if ('richText' in value && Array.isArray(value.richText))
      return richTextOf(value.richText as { text: string }[]);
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

function sheetFromWorksheet(ws: ExcelJS.Worksheet, text: TextCount): SheetModel {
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
        if ((cell.model as { shareType?: string }).shareType === 'array') model.array = true;
      } else {
        const value = toCellValue(cell.value);
        // styled but empty cells stay out of the model
        if (value === null || value === '') return;
        model = { r, c, value, numFmt };
      }
      model.text = formatValue(model.value, numFmt);
      text.add(model.formula);
      text.add(model.text);
      if (typeof model.value === 'string' && model.value !== model.text) text.add(model.value);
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

/** The model of a loaded workbook; throws `EngineLimitError` once its text passes `limits.text`. */
export function modelFromWorkbook(
  workbook: ExcelJS.Workbook,
  limits: Limits = DEFAULT_LIMITS,
  text: TextCount = new TextCount(limits),
): WorkbookModel {
  return { sheets: workbook.worksheets.map((ws) => sheetFromWorksheet(ws, text)) };
}

/** The model of a workbook's verified package: its cells, and its names, notes, rules and sheet states. */
export async function modelOf(pkg: Package, limits: Limits): Promise<WorkbookModel> {
  const text = new TextCount(limits);
  const model = modelFromWorkbook(await loadExcel(pkg, limits, 'model'), limits, text);
  addItems(model, pkg, limits, text);
  model.parts = partInventory(pkg.names);
  return model;
}

export async function parseXlsx(
  buf: Buffer | Uint8Array,
  options?: ReadOptions,
): Promise<WorkbookModel> {
  return oneAtATime(async () => {
    const limits = limitsOf(options);
    return modelOf(readWorkbook(buf, limits), limits);
  });
}
