/**
 * .xlsx -> WorkbookModel, through ExcelJS. Only what the diff and the merge
 * compare is kept: values, formulas, number formats, a fingerprint of the
 * visual style, column widths and merged ranges.
 */
import ExcelJS from 'exceljs';
import { isInternalTarget } from '../common/relationships';
import { attributesOf } from '../common/xml';
import { Package, XML_PART } from '../common/archive';
import { InvalidFileError } from '../common/errors';
import { DEFAULT_LIMITS, limitsOf, type Limits, type ReadOptions } from '../common/limits';
import { TextCount } from '../common/text-count';
import { type ExcelJsSpans, WORKBOOK_PART, withoutSpans } from './size-check';
import {
  excelJsSpansOf,
  isWorkbookPackage,
  readWorkbook,
  writtenCellsOf,
} from './workbook-package';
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
import { offsetFormula } from './formula';
import { oneAtATime } from '../common/one-at-a-time';
import { inventory } from './parts';
import { attachFormatsWhenAsked } from './cell-format';
import { attachResidueWhenAsked, formatSource, residueOf } from './residue';
import { folderOf, parseRelationships, relsPathFor, resolveTarget } from './package';
import { noteReadFrom } from '../common/written-faults';
import { addDataTables } from './data-tables';
import { tablesOf } from './tables';
import { runsOf } from './rich-text';
import { WorksheetText, type XmlCell } from './sheet-xml';
import { decodeLeftEscapes, decodeOoxmlText } from './ooxml-text';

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
 * The parts ExcelJS reads one by one, apart from the sheets: tables,
 * drawings, legacy VML and comments, at the paths it reads them from
 * (size-check.ts `EXCELJS_PART_PATTERNS`; one elsewhere is refused). A file
 * Excel opens can hold one ExcelJS cannot read: a table whose filter buttons
 * are hidden and whose columns have calculated formulas (its table reader
 * then finds fewer columns than filter settings), a chart's own drawing
 * (`c:userShapes`, which it reads as no drawing at all), VML with Excel's
 * unclosed `<br>`. Without one of them it still reads the cells.
 */
const ONE_BY_ONE =
  /^xl\/(?:tables\/table\d+\.xml|drawings\/[a-zA-Z0-9]+\.(?:xml|vml)|comments\d+\.xml)$/;

/** Each package's parts ExcelJS cannot read, found the first time it failed on one. */
const unreadByExcelJs = new WeakMap<Package, ReadonlySet<string>>();

/** The part a relationships part belongs to: `xl/worksheets/_rels/sheet1.xml.rels` is sheet1's. */
function sourceOf(rels: string): string | undefined {
  const match = /^(.*?)_rels\/([^/]+)\.rels$/.exec(rels);
  return match ? `${match[1]}${match[2]}` : undefined;
}

/** A relationship element, empty or not. */
const RELATIONSHIP =
  /<(?:[\w.-]+:)?Relationship\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:[\w.-]+:)?Relationship>)/g;
/** A sheet's element that points at a part ExcelJS reads, by its relationship's id. */
const POINTER =
  /<(?:[\w.-]+:)?(?:tablePart|drawing|legacyDrawing|legacyDrawingHF)\b[^>]*?\s[\w.-]+:id\s*=\s*(?:"([^"]*)"|'([^']*)')[^>]*?\/>/g;

/**
 * For each part, the ids of its relationships to a part ExcelJS is not
 * given (`withheld`): those relationships are left out of ExcelJS's copy of
 * the relationships part, and the elements using them out of its copy of
 * the part, or ExcelJS would look for what it was not given.
 */
function pointersTo(
  pkg: Package,
  withheld: ReadonlySet<string>,
  depth: number,
): Map<string, Set<string>> {
  const out = new Map<string, Set<string>>();
  if (!withheld.size) return out;
  for (const rels of pkg.names) {
    const source = sourceOf(rels);
    if (source === undefined || !pkg.parsable(rels) || withheld.has(source)) continue;
    const ids = new Set<string>();
    for (const rel of parseRelationships(pkg.text(rels) ?? '', depth))
      if (
        isInternalTarget(rel.mode) &&
        withheld.has(pkg.nameOf(resolveTarget(folderOf(source), rel.target)))
      )
        ids.add(rel.id);
    if (!ids.size) continue;
    out.set(rels, ids);
    out.set(source, ids);
  }
  return out;
}

/**
 * ExcelJS's own copy of each part that needs one: without the spans it is
 * not given (size-check.ts `ExcelJsSpans`), and without the relationships
 * to parts it is not given and the elements that use them (`pointersTo`).
 */
function excelJsCopy(
  spans: ExcelJsSpans | undefined,
  pointers: Map<string, Set<string>>,
): (name: string, content: Buffer) => Buffer | undefined {
  return (name, content) => {
    const cut = spans?.get(name);
    const ids = pointers.get(name);
    if (!cut && !ids) return undefined;
    const kept = cut ? withoutSpans(content, cut) : content;
    if (!ids) return kept;
    const text = kept.toString('utf8');
    const out = name.endsWith('.rels')
      ? text.replace(RELATIONSHIP, (tag) => (ids.has(attributesOf(tag).Id ?? '') ? '' : tag))
      : text.replace(POINTER, (tag, double?: string, single?: string) =>
          ids.has(double ?? single ?? '') ? '' : tag,
        );
    return Buffer.from(out, 'utf8');
  };
}

/** ExcelJS's reading of the package, without the parts in `withheld` and their relationships. */
async function excelJsLoad(
  pkg: Package,
  given: (name: string) => boolean,
  withheld: ReadonlySet<string>,
  depth: number,
): Promise<ExcelJS.Workbook> {
  const keep = (name: string): boolean => {
    if (!given(name) || withheld.has(name)) return false;
    const source = sourceOf(name);
    return source === undefined || !withheld.has(source);
  };
  const copy = excelJsCopy(excelJsSpansOf(pkg), pointersTo(pkg, withheld, depth));
  const workbook = new ExcelJS.Workbook();
  // ExcelJS declares its own Buffer type, narrower than Node's
  await workbook.xlsx.load(pkg.archive(keep, copy) as unknown as ExcelJS.Buffer);
  return workbook;
}

/** Whether ExcelJS reads the part, given alone with its relationships. */
async function excelJsReads(pkg: Package, part: string): Promise<boolean> {
  const rels = relsPathFor(part);
  try {
    await new ExcelJS.Workbook().xlsx.load(
      pkg.archive((name) => name === part || name === rels) as unknown as ExcelJS.Buffer,
    );
    return true;
  } catch {
    return false;
  }
}

/**
 * The parts ExcelJS reads one by one (`ONE_BY_ONE`) that it cannot read: one
 * the scan carried unread (not well-formed VML), and each it fails on alone.
 */
async function unreadParts(pkg: Package, given: (name: string) => boolean): Promise<Set<string>> {
  const unread = new Set<string>();
  for (const name of pkg.names) {
    if (!ONE_BY_ONE.test(name) || !given(name)) continue;
    if (!pkg.parsable(name) || !(await excelJsReads(pkg, name))) unread.add(name);
  }
  return unread;
}

const unreadable = (): InvalidFileError =>
  // ExcelJS's own message can quote the file, so it is not passed on
  new InvalidFileError(
    'damaged',
    'The workbook cannot be read. It may be damaged, or written by a program that does not follow the format.',
  );

/**
 * Load a workbook with ExcelJS from its verified package (or from bytes, read
 * here). ExcelJS is given a stored archive written from the verified parts,
 * never the uploaded bytes, without what it is not given (size-check.ts
 * `ExcelJsSpans`). A part of its own it cannot read (`ONE_BY_ONE`) is left
 * out of what it is given, with what points at it, and carried as it is:
 * the writers copy it from the package, which holds every part.
 */
export async function loadExcel(
  source: Uint8Array | Package,
  limits: Limits,
  purpose: LoadPurpose = 'rewrite',
): Promise<ExcelJS.Workbook> {
  const pkg = source instanceof Package ? source : readWorkbook(source, limits);
  if (!isWorkbookPackage(pkg)) throw new Error('loadExcel needs a package read by readWorkbook');
  refuseUnreadSheetParts(pkg);
  const given = givenToExcelJs(purpose);
  const known = unreadByExcelJs.get(pkg);
  // parts the scan carried unread are not in the archive; what points at them must not be either
  const unscanned =
    known ?? new Set(pkg.names.filter((name) => ONE_BY_ONE.test(name) && !pkg.parsable(name)));
  try {
    return await excelJsLoad(pkg, given, unscanned, limits.depth);
  } catch {
    if (known) throw unreadable();
  }
  const unread = await unreadParts(pkg, given);
  unreadByExcelJs.set(pkg, unread);
  if (unread.size === unscanned.size) throw unreadable();
  try {
    return await excelJsLoad(pkg, given, unread, limits.depth);
  } catch {
    throw unreadable();
  }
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

/**
 * The value a sheet's part stores in a cell, read from the part: for a cell
 * whose value ExcelJS read as a date no date can hold. ExcelJS makes a date
 * of every value in a date format, so a formula's cached text or error
 * (`=IF(C2="Summer",#REF!,#REF!)` formatted mm-dd-yy), or a number past the
 * last date, comes out as an invalid date; the stored value is kept instead.
 */
type StoredValue = ((r: number, c: number) => CellValue | undefined) & {
  /** the cell's type attribute in the part (`inlineStr`, `s`, `str`...) */
  typeAt?: (r: number, c: number) => string | null | undefined;
};

const noStoredValue: StoredValue = () => undefined;

/** A cell's cached value as its part writes it: its type attribute and its `<v>` text. */
function storedValueOf(cell: XmlCell): CellValue | undefined {
  const { type, text } = cell.cached;
  switch (type) {
    case 'str':
      return decodeOoxmlText(text);
    case 'e':
      return { error: text };
    case 'b':
      return text !== '0' && text !== 'false';
    case null:
    case 'n': {
      const n = Number(text);
      return text === '' || !Number.isFinite(n) ? undefined : n;
    }
    default:
      return undefined;
  }
}

/** Each sheet's stored values (`StoredValue`), its part read only when a cell first asks. */
function storedValues(
  pkg: Package,
  paths: Map<string, string> | undefined,
  limits: Limits,
): (sheet: string) => StoredValue {
  const read = new Map<string, Map<string, XmlCell>>();
  const cellAt = (sheet: string, r: number, c: number): XmlCell | undefined => {
    let cells = read.get(sheet);
    if (!cells) {
      cells = new Map();
      const path = paths?.get(sheet);
      const xml = path === undefined ? undefined : pkg.text(path);
      for (const row of (xml && new WorksheetText(xml, limits.depth).rows()) || [])
        for (const cell of row.cells) cells.set(cellKey(cell.r, cell.c), cell);
      read.set(sheet, cells);
    }
    return cells.get(cellKey(r, c));
  };
  return (sheet) => {
    const stored: StoredValue = (r, c) => {
      const cell = cellAt(sheet, r, c);
      return cell && storedValueOf(cell);
    };
    stored.typeAt = (r, c) => cellAt(sheet, r, c)?.cached.type;
    return stored;
  };
}

function toCellValue(raw: unknown, r: number, c: number, stored: StoredValue): CellValue {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === 'number' || typeof raw === 'string' || typeof raw === 'boolean') return raw;
  if (raw instanceof Date)
    return Number.isNaN(raw.getTime()) ? (stored(r, c) ?? null) : { date: raw.toISOString() };
  if (typeof raw === 'object') {
    const value = raw as Record<string, unknown>;
    if ('error' in value) return { error: String(value.error) };
    if ('richText' in value && Array.isArray(value.richText))
      return richTextOf(value.richText as { text: string }[]);
    if ('text' in value && typeof value.text === 'string') return value.text;
    if ('result' in value) return toCellValue(value.result, r, c, stored);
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

/**
 * A shared formula's child cell, filled from its master as Excel fills it, by
 * the engine's own reference scan (formula.ts `offsetFormula`): only real
 * references move, never text in a string literal, a quoted sheet's name, a
 * structured reference or a defined name. ExcelJS's own fill moved any
 * cell-like text, so =IF(C$17="WD1",…) read as "WD2" one row down (the
 * real-file run, 17 December). Undefined for any other cell.
 */
function sharedChild(ws: ExcelJS.Worksheet, cell: ExcelJS.Cell): string | undefined {
  const masterAt = (cell.model as { sharedFormula?: string }).sharedFormula;
  if (!masterAt) return undefined;
  const master = ws.getCell(masterAt);
  const own = (master.model as { formula?: string }).formula;
  if (!own) return undefined;
  const from = { r: Number(master.row), c: Number(master.col) };
  const text = own.startsWith('=') ? own.slice(1) : own;
  return offsetFormula(text, Number(cell.row) - from.r, Number(cell.col) - from.c);
}

function sheetFromWorksheet(
  ws: ExcelJS.Worksheet,
  text: TextCount,
  stored: StoredValue,
): SheetModel {
  const cells: Record<string, CellModel> = {};
  let rowCount = 0;
  let colCount = 0;
  ws.eachRow({ includeEmpty: false }, (row, r) => {
    row.eachCell({ includeEmpty: false }, (cell, c) => {
      if (cell.type === ExcelJS.ValueType.Merge) return;
      const numFmt = cell.numFmt || undefined;
      let model: CellModel;
      if (cell.type === ExcelJS.ValueType.Formula) {
        let formula = sharedChild(ws, cell) ?? cell.formula;
        if (!formula) return;
        if (formula.startsWith('=')) formula = formula.slice(1);
        const result = toCellValue(cell.result, r, c, stored);
        // a formula's text as the part stores it, which ExcelJS leaves escaped (ooxml-text.ts)
        const value = typeof result === 'string' ? decodeOoxmlText(result) : result;
        model = { r, c, formula, value, numFmt };
        const shared = cell.model as { shareType?: string; ref?: string };
        if (shared.shareType === 'array') {
          model.array = true;
          if (shared.ref?.includes(':') && shared.ref.split(':')[0] !== shared.ref.split(':')[1])
            model.spill = shared.ref;
        }
      } else {
        let value = toCellValue(cell.value, r, c, stored);
        // ExcelJS decodes shared strings and rich text (ooxml-text.ts), not a plain inline string
        if (typeof value === 'string' && value.includes('_x')) {
          if (typeof cell.value === 'string' && stored.typeAt?.(r, c) === 'inlineStr')
            value = decodeOoxmlText(value);
          // a shared string ExcelJS decoded in capitals only: the small-letter ones it left
          else value = decodeLeftEscapes(value);
        }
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

/**
 * The model of a loaded workbook; throws `EngineLimitError` once its text
 * passes `limits.text`. `stored` gives a sheet's stored values, for cells
 * ExcelJS read as invalid dates (`StoredValue`); without it they are empty.
 */
export function modelFromWorkbook(
  workbook: ExcelJS.Workbook,
  limits: Limits = DEFAULT_LIMITS,
  text: TextCount = new TextCount(limits),
  stored: (sheet: string) => StoredValue = () => noStoredValue,
): WorkbookModel {
  return { sheets: workbook.worksheets.map((ws) => sheetFromWorksheet(ws, text, stored(ws.name))) };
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
  const sheetParts = workbookParts(pkg, limits)?.sheets;
  const model = complete(
    modelFromWorkbook(
      await loadExcel(pkg, limits, 'model'),
      limits,
      text,
      storedValues(pkg, sheetParts, limits),
    ),
  );
  addDataTables(model, pkg, limits);
  // the widths as the parts write them: ExcelJS's copy has its column spans clipped (column-widths.ts)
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
    // a merge that wrote these bytes finds its verdict on them by them (its self-check)
    noteReadFrom(model, buf);
    return model;
  });
}
