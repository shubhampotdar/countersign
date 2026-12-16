/**
 * .xlsx -> WorkbookModel, through ExcelJS. Only what the diff and the merge
 * compare is kept: values, formulas, number formats, a fingerprint of the
 * visual style, column widths and merged ranges.
 */
import ExcelJS from 'exceljs';
import { isInternalTarget } from '../common/relationships';
import { Package, XML_PART } from '../common/archive';
import { InvalidFileError } from '../common/errors';
import { DEFAULT_LIMITS, limitsOf, type Limits, type ReadOptions } from '../common/limits';
import { TextCount } from '../common/text-count';
import { WORKBOOK_PART } from './size-check';
import { isWorkbookPackage, readWorkbook, writtenCellsOf } from './workbook-package';
import {
  cellKey,
  complete,
  type CellModel,
  type CellValue,
  type SheetModel,
  type Workbook,
  type WorkbookModel,
} from './types';
import { addItems, workbookParts } from './items-read';
import { keepWidthRuns, widthRunsOf } from './column-widths';
import { formatValue } from './values';
import { oneAtATime } from '../common/one-at-a-time';
import { inventory } from './parts';
import { attachFormatsWhenAsked } from './cell-format';
import { attachResidueWhenAsked, formatSource, residueOf } from './residue';
import { folderOf, parseRelationships, relsPathFor, resolveTarget } from './package';
import { unmergedOf } from './unmodelled';
import { faultsOf, wayThroughOf } from '../common/written-faults';
import { addDataTables } from './data-tables';
import { tablesOf } from './tables';
import { runsOf } from './rich-text';

export { readWorkbook };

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
 * ExcelJS reads a worksheet only from a part named `xl/worksheets/sheetN.xml`
 * and passes over any other, so a workbook that keeps a sheet elsewhere
 * (which the format allows) would lose that sheet without a word. It is
 * refused, naming the parts.
 */
function refuseUnreadSheetParts(pkg: Package): void {
  const rels = parseRelationships(pkg.text(relsPathFor(WORKBOOK_PART)) ?? '');
  const elsewhere = rels
    .filter((rel) => (rel.type ?? '').endsWith('/worksheet') && isInternalTarget(rel.mode))
    .map((rel) => resolveTarget(folderOf(WORKBOOK_PART), rel.target ?? ''))
    .filter((part) => !/^xl\/worksheets\/sheet\d+\.xml$/.test(part));
  if (elsewhere.length)
    throw new InvalidFileError(
      'unsupported',
      `The workbook keeps ${elsewhere.length === 1 ? 'a sheet' : 'sheets'} under a part name the engine cannot read (${elsewhere.join(', ')}), so ${elsewhere.length === 1 ? 'it' : 'they'} would be left out. Save the file again in Excel, which names its parts the usual way.`,
    );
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
  if (!isWorkbookPackage(pkg)) throw new Error('loadExcel needs a package read by readWorkbook');
  refuseUnreadSheetParts(pkg);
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
        const shared = cell.model as { shareType?: string; ref?: string };
        if (shared.shareType === 'array') {
          model.array = true;
          if (shared.ref?.includes(':') && shared.ref.split(':')[0] !== shared.ref.split(':')[1])
            model.spill = shared.ref;
        }
      } else {
        const value = toCellValue(cell.value);
        // styled but empty cells stay out of the model
        if (value === null || value === '') return;
        model = { r, c, value, numFmt };
        const runs = runsOf(cell.value);
        if (runs) model.runs = runs;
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
const SHEET_DATA = Buffer.from('sheetData');

/** A sheet part up to its cells, where its column definitions are: a large sheet is not decoded whole. */
function headOf(pkg: Package, path: string): string | undefined {
  const bytes = pkg.content(path);
  if (!bytes) return undefined;
  const at = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).indexOf(SHEET_DATA);
  return new TextDecoder().decode(at < 0 ? bytes : bytes.subarray(0, at)).replace(/^\uFEFF/, '');
}

export async function modelOf(pkg: Package, limits: Limits): Promise<Workbook> {
  const text = new TextCount(limits);
  const model = complete(modelFromWorkbook(await loadExcel(pkg, limits, 'model'), limits, text));
  addDataTables(model, pkg, limits);
  // the widths as the parts write them: ExcelJS's copy has its column spans clipped (column-widths.ts)
  const sheetParts = workbookParts(pkg, limits)?.sheets;
  for (const sheet of model.sheets) {
    const path = sheetParts?.get(sheet.name);
    // the part as written, not the copy ExcelJS is given; only what comes before the cells
    const xml = path ? headOf(pkg, path) : undefined;
    if (xml) keepWidthRuns(sheet, widthRunsOf(xml));
  }
  addItems(model, pkg, limits, text);
  const tables = [...tablesOf(pkg, limits)].flatMap(([sheet, list]) =>
    list.map((table) => ({
      name: table.name,
      sheet,
      ...table.range,
      columns: table.columns,
      ...(table.id ? { id: table.id } : {}),
      ...(table.columnIds.every(Boolean) ? { columnIds: table.columnIds } : {}),
      headerRows: table.headerRow === null ? 0 : 1,
      totalsRows: table.totalsRow ? 1 : 0,
    })),
  );
  model.tables = tables;
  model.parts = inventory(pkg, limits);
  // what the package holds beyond the model, for comparisons (residue.ts): built when one first
  // asks, from the sheets' names as read now, so a write or a recalculation never pays for it
  const names = model.sheets.map((sheet) => sheet.name);
  // formats alone are read without the rest of the residue, which then reuses them
  let source: ReturnType<typeof formatSource> | null = null;
  const sourced = (): ReturnType<typeof formatSource> => (source ??= formatSource(pkg, limits));
  let residue: ReturnType<typeof residueOf> | null = null;
  const built = (): ReturnType<typeof residueOf> =>
    (residue ??= sourced() && residueOf(pkg, limits, names, sourced()));
  attachResidueWhenAsked(model, built);
  // each cell's format, all it says: the one answer to whether it changed (cell-format.ts)
  for (const [i, sheet] of model.sheets.entries())
    attachFormatsWhenAsked(sheet, () => {
      const read = sourced();
      return read && { cells: read.cellsOf(names[i] ?? '') ?? {}, styles: read.styles.whole };
    });
  // empty cells with a format stay out of the model, but ExcelJS holds them: the merge budget counts them
  const written = writtenCellsOf(pkg) ?? 0;
  let modelled = 0;
  for (const sheet of model.sheets) for (const _ in sheet.cells) modelled++;
  if (written > modelled) model.writtenCells = written;
  return model;
}

export async function parseXlsx(
  buf: Buffer | Uint8Array,
  options?: ReadOptions,
): Promise<Workbook> {
  return oneAtATime(async () => {
    const limits = limitsOf(options);
    const model = await modelOf(readWorkbook(buf, limits), limits);
    // a merge's output: what it could not merge outside the cells
    const unmerged = unmergedOf(buf);
    if (unmerged.length) model.unmerged = unmerged;
    // a file the engine wrote: what Excel would repair in it
    const faults = faultsOf(buf);
    if (faults.length) model.faults = faults;
    const way = faults.length ? wayThroughOf(buf) : undefined;
    if (way) model.wayThrough = way;
    return model;
  });
}
