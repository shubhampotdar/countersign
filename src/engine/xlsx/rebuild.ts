/**
 * The fallback writer: rebuild the merged workbook with ExcelJS, on top of
 * Main's file so workbook-level parts (theme, styles, defined names, calc
 * settings) survive. Sheets whose rows and columns did not move are updated
 * in place (keeping conditional formatting, validation and the like); sheets
 * with inserted or deleted rows or columns are rebuilt cell by cell, copying
 * styles, widths and heights from wherever each row and column came from.
 * ExcelJS drops parts it does not model (charts, pivot tables, images...), so
 * the patch writer (patch.ts) is always tried first.
 */
import ExcelJS from 'exceljs';
import { Package } from '../common/archive';
import { codeNamesOf, keepCodeNames, type CodeNames } from './code-names';
import { keepMacros } from './macros';
import type { Limits } from '../common/limits';
import { must } from '../common/must';
import { parseA1, parseRange } from './a1';
import { loadExcel, readWorkbook } from './parse';
import {
  isIdentityAxis,
  mergedIndex,
  sourceSheetName,
  type MergePlan,
  type Origin,
  type PlanSheet,
  type SourceSide,
} from './plan';
import {
  cellKey,
  splitCellKey,
  type CellModel,
  type CellValue,
  type SheetModel,
  type WorkbookModel,
} from './types';
import { carryFromMain } from './carry';
import { encodeOoxmlText } from './ooxml-text';

export interface WriteSources {
  main: Buffer;
  branch?: Buffer;
  base?: Buffer;
}

/** The sources of a write, each read and checked once; the writers pass these on. */
export interface ReadSources {
  main: Package;
  branch?: Package;
  base?: Package;
}

/** Read each source once; a source already read is kept as it is. */
export function readSources(sources: WriteSources | ReadSources, limits: Limits): ReadSources {
  const read = (source: Buffer | Package): Package =>
    source instanceof Package ? source : readWorkbook(source, limits);
  return {
    main: read(sources.main),
    branch: sources.branch && read(sources.branch),
    base: sources.base && read(sources.base),
  };
}

/** A model value as ExcelJS takes it: dates as Date objects, errors as error values. */
function excelValue(
  value: CellValue,
): null | number | string | boolean | Date | ExcelJS.CellErrorValue {
  if (value === null || typeof value !== 'object') return value;
  // ExcelJS lists the common error codes; a code read from a file is written back as it was
  if ('error' in value) return { error: value.error } as ExcelJS.CellErrorValue;
  return new Date(value.date);
}

/** A model cell as an ExcelJS value: a formula with its cached result, or the constant. */
export function toExcelCellValue(cell: CellModel): ExcelJS.CellValue {
  // text as SpreadsheetML stores it (ooxml-text.ts): ExcelJS writes it as given
  const value =
    typeof cell.value === 'string' ? encodeOoxmlText(cell.value) : excelValue(cell.value);
  // ExcelJS treats a null result and no result alike
  if (cell.formula) return { formula: cell.formula, result: value ?? undefined };
  // rich text keeps its runs (rich-text.ts)
  if (cell.runs && typeof cell.value === 'string')
    return {
      richText: cell.runs.map((run) => ({ ...run, text: encodeOoxmlText(run.text) })),
    } as unknown as ExcelJS.CellRichTextValue;
  return value;
}

/** A deep copy of plain data: ExcelJS styles and sheet settings are plain JSON. */
function copyOf<T>(value: T): T {
  return JSON.parse(JSON.stringify(value)) as T;
}

function cloneStyle(style: Partial<ExcelJS.Style> | undefined): Partial<ExcelJS.Style> {
  return style ? copyOf(style) : {};
}

/**
 * A deep copy of a sheet setting. A sheet read from a file may lack one
 * (ExcelJS then leaves it undefined, whatever its types say), and an empty
 * object stands in.
 */
function settingCopy<T extends object>(value: T | undefined): T {
  return value ? copyOf(value) : ({} as T);
}

/** The cell a merged cell takes its style from; null: the side it comes from has no cell (the default format). */
type StyleLookup = (key: string) => ExcelJS.Cell | null | undefined;

/** Rewrite one worksheet in place so its values and formulas match `sheet`. */
function updateSheetInPlace(
  worksheet: ExcelJS.Worksheet,
  sheet: SheetModel,
  styleFrom: StyleLookup,
  /** places whose format is the draft's that hold no content (an empty cell's format, a cleared one) */
  formattedOnly: string[] = [],
): void {
  // clear cells that no longer have content (keep their styling)
  worksheet.eachRow({ includeEmpty: false }, (row, r) => {
    row.eachCell({ includeEmpty: false }, (cell, c) => {
      if (cell.type === ExcelJS.ValueType.Merge) return;
      if (!sheet.cells[cellKey(r, c)]) cell.value = null;
    });
  });
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const target = worksheet.getCell(cell.r, cell.c);
    const source = styleFrom(key);
    if (source) target.style = cloneStyle(source.style);
    else if (source === null) target.style = {};
    target.value = toExcelCellValue(cell);
    if (cell.numFmt && target.numFmt !== cell.numFmt) target.numFmt = cell.numFmt;
  }
  for (const key of formattedOnly) {
    if (sheet.cells[key]) continue;
    const { r, c } = splitCellKey(key);
    const source = styleFrom(key);
    if (source) worksheet.getCell(r, c).style = cloneStyle(source.style);
    else if (source === null && worksheet.findCell(r, c)) worksheet.getCell(r, c).style = {};
  }
}

/** Old position -> merged position along one axis, for the positions `side` has. */
function positionMap(origins: Origin[], side: SourceSide): Map<number, number> {
  const map = new Map<number, number>();
  origins.forEach((origin, i) => {
    const position = origin[side];
    if (position !== undefined) map.set(position, i + 1);
  });
  return map;
}

/** Rule types ExcelJS writes from their formulas. */
const FORMULA_RULES = new Set(['expression', 'cellIs']);

/**
 * Drop the conditional format rules ExcelJS read without their formulas: the
 * x14 extension's expression and comparison rules, which Excel writes for a
 * rule that reads another sheet. ExcelJS reads only their type, and fails
 * writing them. The item writer then puts the sheet's rules back from the
 * source's XML (items-write.ts), or the write names what it lost.
 */
function withoutUnreadRules(worksheet: ExcelJS.Worksheet): void {
  const formats = (
    worksheet as ExcelJS.Worksheet & {
      conditionalFormattings: Array<{ rules: Array<{ type: string; formulae?: unknown[] }> }>;
    }
  ).conditionalFormattings;
  for (const format of formats)
    format.rules = format.rules.filter(
      (rule) => !FORMULA_RULES.has(rule.type) || (rule.formulae?.length ?? 0) > 0,
    );
  const kept = formats.filter((format) => format.rules.length);
  formats.splice(0, formats.length, ...kept);
}

/** The source workbooks of a merge, loaded with ExcelJS. */
class Sources {
  private constructor(private readonly workbooks: Partial<Record<SourceSide, ExcelJS.Workbook>>) {}

  static async load(sources: ReadSources, limits: Limits): Promise<Sources> {
    return new Sources({
      main: await loadExcel(sources.main, limits, 'model'),
      branch: sources.branch ? await loadExcel(sources.branch, limits, 'model') : undefined,
      base: sources.base ? await loadExcel(sources.base, limits, 'model') : undefined,
    });
  }

  worksheet(side: SourceSide, name: string | undefined): ExcelJS.Worksheet | undefined {
    return name ? this.workbooks[side]?.getWorksheet(name) : undefined;
  }

  /** The source cell a merged cell takes its style from, per the plan; null when that side has none there. */
  styleCell(planSheet: PlanSheet, key: string): ExcelJS.Cell | null | undefined {
    const source = planSheet.styleFrom[key];
    if (!source) return undefined;
    const worksheet = this.worksheet(source.side, sourceSheetName(planSheet, source.side));
    if (!worksheet) return undefined;
    return worksheet.findCell(source.r, source.c) ?? null;
  }
}

/** The side a merged row or column takes its width or height from: Main, else the draft, else the starting point. */
function axisSource(
  planSheet: PlanSheet,
  origin: Origin,
): { side: SourceSide; position: number } | null {
  if (origin.main !== undefined && planSheet.mainName)
    return { side: 'main', position: origin.main };
  if (origin.branch !== undefined && planSheet.branchName)
    return { side: 'branch', position: origin.branch };
  if (origin.base !== undefined && planSheet.baseName)
    return { side: 'base', position: origin.base };
  return null;
}

/** The cell at the same place on Main (or else the draft), for cells with no style source of their own. */
function fallbackStyleCell(
  sources: Sources,
  planSheet: PlanSheet,
  row: Origin,
  col: Origin,
): ExcelJS.Cell | undefined {
  if (row.main !== undefined && col.main !== undefined && planSheet.mainName)
    return sources.worksheet('main', planSheet.mainName)?.findCell(row.main, col.main);
  if (row.branch !== undefined && col.branch !== undefined && planSheet.branchName)
    return sources.worksheet('branch', planSheet.branchName)?.findCell(row.branch, col.branch);
  return undefined;
}

/** A row as ExcelJS models it; its cells' addresses are A1 text at run time, whatever its types say. */
interface HeldRow {
  cells: Array<{ address: unknown }>;
}

/**
 * The positions of a worksheet that hold a cell, styled empty cells
 * included, as [row, column]. ExcelJS's model lists the cells it holds
 * without creating any, where walking rows and columns would create them.
 */
function heldPositions(worksheet: ExcelJS.Worksheet | undefined): Array<[number, number]> {
  if (!worksheet) return [];
  const rows = (worksheet.model as unknown as { rows?: HeldRow[] }).rows ?? [];
  const out: Array<[number, number]> = [];
  for (const row of rows) {
    for (const cell of row.cells) {
      if (typeof cell.address !== 'string') continue;
      const { r, c } = parseA1(cell.address);
      out.push([r, c]);
    }
  }
  return out;
}

/**
 * The merged positions that can take a style: those the plan gives a style
 * source, and those where Main or the draft holds a cell. Any other position
 * has no cell to copy a style from, so it stays unstyled.
 */
function styledPositions(planSheet: PlanSheet, sources: Sources): Array<{ r: number; c: number }> {
  const width = planSheet.cols.length;
  const keys = new Set<number>();
  const add = (r: number, c: number): void => {
    if (r && c) keys.add((r - 1) * width + (c - 1));
  };
  for (const key of Object.keys(planSheet.styleFrom)) {
    const { r, c } = splitCellKey(key);
    add(r, c);
  }
  for (const side of ['main', 'branch'] as const) {
    const rows = mergedIndex(planSheet.rows, side);
    const cols = mergedIndex(planSheet.cols, side);
    for (const [r, c] of heldPositions(sources.worksheet(side, sourceSheetName(planSheet, side))))
      add(r < rows.length ? rows[r] : 0, c < cols.length ? cols[c] : 0);
  }
  return [...keys].map((key) => ({ r: Math.floor(key / width) + 1, c: (key % width) + 1 }));
}

/** Fill a new worksheet with a planned sheet: widths and heights, styles, values, merged ranges. */
function rebuildSheet(
  worksheet: ExcelJS.Worksheet,
  template: ExcelJS.Worksheet,
  templateSide: SourceSide,
  planSheet: PlanSheet,
  sheet: SheetModel,
  sources: Sources,
): void {
  planSheet.cols.forEach((origin, index) => {
    const source = axisSource(planSheet, origin);
    if (!source) return;
    const sourceSheet = sources.worksheet(source.side, sourceSheetName(planSheet, source.side));
    const column = sourceSheet?.getColumn(source.position);
    if (column?.width) worksheet.getColumn(index + 1).width = column.width;
    if (column?.hidden) worksheet.getColumn(index + 1).hidden = true;
  });
  planSheet.rows.forEach((origin, index) => {
    const source = axisSource(planSheet, origin);
    if (!source) return;
    const sourceSheet = sources.worksheet(source.side, sourceSheetName(planSheet, source.side));
    const row = sourceSheet?.findRow(source.position);
    if (row?.height) worksheet.getRow(index + 1).height = row.height;
    if (row?.hidden) worksheet.getRow(index + 1).hidden = true;
  });
  // styles, empty styled cells included, for the positions a side holds a cell at
  for (const { r, c } of styledPositions(planSheet, sources)) {
    const row = planSheet.rows[r - 1];
    const col = planSheet.cols[c - 1];
    const own = sources.styleCell(planSheet, cellKey(r, c));
    // the side the format comes from has no cell there: the default format
    if (own === null) continue;
    const styleCell = own ?? fallbackStyleCell(sources, planSheet, row, col);
    if (styleCell?.style && Object.keys(styleCell.style).length)
      worksheet.getCell(r, c).style = cloneStyle(styleCell.style);
  }
  for (const cell of Object.values(sheet.cells)) {
    const target = worksheet.getCell(cell.r, cell.c);
    target.value = toExcelCellValue(cell);
    if (cell.numFmt) target.numFmt = cell.numFmt;
  }
  // merged ranges from the template, remapped
  const rowMap = positionMap(planSheet.rows, templateSide);
  const colMap = positionMap(planSheet.cols, templateSide);
  for (const merge of template.model.merges ?? []) {
    const range = parseRange(merge);
    const r1 = rowMap.get(range.r1);
    const r2 = rowMap.get(range.r2);
    const c1 = colMap.get(range.c1);
    const c2 = colMap.get(range.c2);
    if (!r1 || !r2 || !c1 || !c2) continue;
    if (r1 === r2 && c1 === c2) continue;
    try {
      worksheet.mergeCells(r1, c1, r2, c2);
    } catch {
      // overlaps a merge already made: keep the first
    }
  }
}

/** Write a merged model to .xlsx using Main's file as the template. */
/**
 * The code names of the merged workbook: Main's, sheet by sheet as each
 * sheet is named now; a sheet only the draft has keeps the draft's, unless
 * another sheet already has it.
 */
function mergedCodeNames(plan: MergePlan, read: ReadSources, limits: Limits): CodeNames {
  const main = codeNamesOf(read.main, limits);
  const branch = read.branch
    ? codeNamesOf(read.branch, limits)
    : { sheets: new Map<string, string>() };
  const sheets = new Map<string, string>();
  for (const sheet of plan.sheets) {
    const code = sheet.mainName !== undefined ? main.sheets.get(sheet.mainName) : undefined;
    if (code !== undefined) sheets.set(sheet.name, code);
  }
  const taken = new Set(sheets.values());
  for (const sheet of plan.sheets) {
    if (sheet.mainName !== undefined || sheet.branchName === undefined) continue;
    const code = branch.sheets.get(sheet.branchName);
    if (code === undefined || taken.has(code)) continue;
    sheets.set(sheet.name, code);
    taken.add(code);
  }
  return { ...(main.workbook === undefined ? {} : { workbook: main.workbook }), sheets };
}

export async function writeMergedXlsx(
  model: WorkbookModel,
  plan: MergePlan,
  writeSources: WriteSources | ReadSources,
  limits: Limits,
): Promise<Buffer> {
  const read = readSources(writeSources, limits);
  // the output is a second workbook loaded from Main's package, since the sources must stay as read
  const out = await loadExcel(read.main, limits);
  const sources = await Sources.load(read, limits);
  const finalOrder: ExcelJS.Worksheet[] = [];
  /** sheets kept in place: name in the result -> name in Main */
  const inPlaceSheets = new Map<string, string>();
  let rebuiltCount = 0;

  plan.sheets.forEach((planSheet, i) => {
    const sheet = model.sheets[i];
    const inPlace =
      planSheet.mainName !== undefined &&
      isIdentityAxis(planSheet.rows, 'main') &&
      isIdentityAxis(planSheet.cols, 'main');
    if (inPlace) {
      const worksheet = must(
        out.getWorksheet(planSheet.mainName),
        `Main's file has the sheet “${planSheet.mainName}”`,
      );
      // style only needs copying where it came from the draft
      updateSheetInPlace(
        worksheet,
        sheet,
        (key) =>
          planSheet.styleFrom[key]?.side === 'branch'
            ? sources.styleCell(planSheet, key)
            : undefined,
        Object.keys(planSheet.styleFrom).filter(
          (key) => planSheet.styleFrom[key].side === 'branch',
        ),
      );
      finalOrder.push(worksheet);
      inPlaceSheets.set(planSheet.name, planSheet.mainName as string);
      return;
    }
    const templateSide: SourceSide = planSheet.mainName ? 'main' : 'branch';
    const template = must(
      sources.worksheet(templateSide, sourceSheetName(planSheet, templateSide)),
      `“${planSheet.name}” is rebuilt from a sheet of the ${templateSide} file`,
    );
    // a temporary name: the final names may still be taken by sheets about to be removed
    const worksheet = out.addWorksheet(`__countersign_tmp_${rebuiltCount++}`, {
      properties: settingCopy(template.properties),
      pageSetup: settingCopy(template.pageSetup),
      views: settingCopy(template.views),
      headerFooter: settingCopy(template.headerFooter),
      state: template.state,
    });
    rebuildSheet(worksheet, template, templateSide, planSheet, sheet, sources);
    finalOrder.push(worksheet);
  });
  // remove template sheets that were rebuilt or dropped (`worksheets` is a copy)
  for (const worksheet of out.worksheets) {
    if (!finalOrder.includes(worksheet)) out.removeWorksheet(worksheet.id);
  }
  finalOrder.forEach((worksheet, i) => {
    const finalName = plan.sheets[i].name;
    if (worksheet.name !== finalName) worksheet.name = finalName;
    // ExcelJS writes sheets by this internal number, which its types do not declare
    (worksheet as ExcelJS.Worksheet & { orderNo: number }).orderNo = i + 1;
  });
  out.calcProperties = { ...out.calcProperties, fullCalcOnLoad: true };
  for (const worksheet of out.worksheets) withoutUnreadRules(worksheet);
  // ExcelJS drops a VBA project; Main's is put back as it was, with the code names its macros
  // call the workbook and sheets by, and its connections and custom XML (Power Query), which
  // nothing in the cells points into
  return carryFromMain(
    await keepCodeNames(
      await keepMacros(Buffer.from(await out.xlsx.writeBuffer()), read.main),
      mergedCodeNames(plan, read, limits),
      limits,
    ),
    read.main,
    inPlaceSheets,
    model,
  );
}
