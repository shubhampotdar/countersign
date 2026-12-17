/**
 * Lossless writer: patch Main's original .xlsx package instead of regenerating it.
 *
 * - Every zip entry we do not need to touch is copied byte for byte (charts,
 *   drawings, pivot tables, images, macros, styles, shared strings, themes...).
 * - Sheets whose rows did not move: only the changed <c> elements are rewritten.
 * - Sheets where rows or columns were inserted, deleted or moved (and that
 *   use only supported features): <sheetData> is regenerated with each cell
 *   keeping its original style index, each column's own settings (<cols>)
 *   move with it, and every address stored elsewhere in that sheet (merged
 *   cells, conditional formats, data validation, hyperlinks, autofilter,
 *   drawing anchors) plus chart series and defined names pointing at it are
 *   shifted the same way Excel would (shift-refs.ts).
 * - calcChain.xml is dropped and Excel is asked to recalculate on open.
 *
 * Anything we cannot patch safely (a row or column edit inside a table,
 * a pivot table, an array formula or a filtered range; a sheet added with
 * parts of its own...) returns a reason, and the caller falls back to the
 * ExcelJS rebuild, which is reported to the user.
 */
import type JSZip from 'jszip';
import { recordsFormula } from './range-records';
import { collectGarbage } from '../common/collect-garbage';
import { isInternalTarget } from '../common/relationships';
import { sameRuns } from './rich-text';
import { sheetCodeName } from './code-names';
import type { Package } from '../common/archive';
import type { Limits } from '../common/limits';
import { must } from '../common/must';
import { XmlText, type Splice } from '../common/xml-edit';
import { MAX_COL, lettersToCol, parseRange, quoteSheetName, toA1 } from './a1';
import { movedColumnAttributes, withColumnAttributes } from './col-attributes';
import { columnSource, tablesOnSheet, type ColumnSource } from './table-columns';
import { AxisMap, relativeSignature, type SheetTransform } from './formula';
import {
  folderOf,
  openPackage,
  partText,
  readRels,
  relsPathFor,
  resolveTarget,
  type XlsxPackage,
} from './package';
import {
  addedSheetXml,
  addSheetPart,
  removeSheetParts,
  sheetsInOrder,
  titlesInOrder,
  type SheetSlot,
} from './patch-sheets';
import {
  axisMapFromOrigins,
  keepsPositions,
  mergedIndex,
  type MergePlan,
  type Origin,
  type PlanSheet,
} from './plan';
import {
  cellXml,
  formulaInfo,
  rowAttributes,
  rowXml,
  setAttribute,
  styleIndexAt,
  styleIndexOf,
  WorksheetText,
  valueParts,
  type CellMove,
  type XmlCell,
  type XmlRow,
} from './sheet-xml';
import {
  sheetRangeSplices,
  shiftChartFormulas,
  shiftTableFormulas,
  shiftControlFormulas,
  shiftDefinedNames,
  shiftDrawingAnchors,
  type ShiftRefs,
} from './shift-refs';
import { StyleImporter } from './styles';
import {
  cellKey,
  isEmptyCell,
  splitCellKey,
  type CellModel,
  type SheetModel,
  type WorkbookModel,
} from './types';
import { sameComputed, sameConstant, TYPED_FORMATS } from './values';
import { escapeXml } from '../common/xml';
import { ROW_SETTINGS } from './row-attributes';
import { unshiftedNotice, unshiftedReferences } from './ref-scan';
import {
  extensionSplices,
  objectAnchorSplices,
  shiftComments,
  shiftLegacyDrawing,
  shiftPivotCache,
  shiftPivotTable,
  shiftTable,
} from './shift-parts';

export interface PatchResult {
  ok: true;
  buffer: Buffer;
  /** package parts whose bytes changed */
  touched: string[];
  restructured: string[];
  notices: string[];
  /** what of the draft's the merged file does not have, each as its notice says it (the write's `lost`) */
  lost: string[];
}
export interface PatchRefusal {
  ok: false;
  reason: string;
  /** the change that sent the write to the rebuild, as a person makes it ("inserting or deleting columns on “Data”") */
  change?: string;
}

export interface PatchInput {
  /** Main's original package (the template) */
  main: Buffer | Package;
  /** the draft's package, used only to copy style indexes when styles are identical */
  branch?: Buffer | Package;
  /** Main as a model (as parsed from `main`) */
  mainModel: WorkbookModel;
  /** the result to write (merged, values recalculated) */
  model: WorkbookModel;
  plan: MergePlan;
  limits: Limits;
  /** the draft as a model (as parsed from `branch`): a sheet it added is brought in only with it */
  branchModel?: WorkbookModel;
}

const PIVOT_CACHE_PART = /pivotCacheDefinition\d*\.xml$/;

/** Sheet text read (characters) after which the garbage of the sheets before is collected. */
const COLLECT_AFTER = 32 * 1024 * 1024;

/** charts, and the newer kinds (waterfall, funnel, map...) Excel stores as chartEx parts */
const CHART_PART = /^xl\/charts\/chart(Ex)?\d*\.xml$/;
const CONTROL = /\/(ctrlProp|vmlDrawing)$/;
const CALC_CHAIN_PART = /calcChain\.xml$/;

/** Style table of a package. */
const STYLES_PART = 'xl/styles.xml';

function refuse(reason: string, change?: string): PatchRefusal {
  return change ? { ok: false, reason, change } : { ok: false, reason };
}

/** The first reason the plan cannot be written by patching Main's package, if there is one. */
function planRefusal(plan: MergePlan, pkg: XlsxPackage, canAdd: boolean): PatchRefusal | null {
  // Main's sheets, each at most once, under its own name or a new one (renamed in place below),
  // in any order (put in order below), some removed (taken out below); the draft's sheets added
  // (brought in below) when the draft's file and model are given
  const mainSheets = new Set(pkg.order);
  const kept = plan.sheets.filter((planSheet) => planSheet.kind !== 'branch');
  const planned = kept.map((planSheet) => planSheet.mainName);
  if (
    planned.some((name) => name === undefined || !mainSheets.has(name)) ||
    new Set(planned).size !== planned.length
  )
    return refuse('sheets were added', 'adding a sheet');
  if (!canAdd && kept.length < plan.sheets.length)
    return refuse('sheets were added', 'adding a sheet');
  return null;
}

/**
 * Formatting the draft changed is copied as a style index from the draft's
 * package: as it is when both style tables are identical, otherwise imported
 * into Main's style table.
 */
class DraftStyles {
  /** Main's style table added to for Main's own cells (a typed date's format), when there is no importer */
  private own: StyleImporter | null = null;

  private constructor(
    readonly pkg: XlsxPackage | null,
    private readonly sameTable: boolean,
    private readonly importer: StyleImporter | null,
    private readonly mainStyles: string | null,
    private readonly maxDepth = 0,
  ) {}

  static async open(
    mainZip: JSZip,
    branch: Buffer | Package | undefined,
    limits: Limits,
  ): Promise<DraftStyles> {
    const depth = limits.depth;
    const mainBytes = await mainZip.file(STYLES_PART)?.async('nodebuffer');
    const mainStyles = mainBytes?.toString('utf8') ?? null;
    const pkg = branch ? await openPackage(branch, limits) : null;
    if (!pkg) return new DraftStyles(null, false, null, mainStyles, depth);
    const branchStyles = await pkg.zip.file(STYLES_PART)?.async('nodebuffer');
    if (!mainBytes || !branchStyles) return new DraftStyles(pkg, false, null, mainStyles, depth);
    if (mainBytes.equals(branchStyles)) return new DraftStyles(pkg, true, null, mainStyles, depth);
    const importer = new StyleImporter(mainStyles ?? '', branchStyles.toString('utf8'), depth);
    return new DraftStyles(pkg, false, importer, mainStyles, depth);
  }

  /** The style index for Main's style `s` with a number format of its own (a typed date's). */
  withNumberFormat(s: string | undefined, formatCode: string): string | undefined {
    if (!this.mainStyles) return undefined;
    this.own ??=
      this.importer ?? new StyleImporter(this.mainStyles, this.mainStyles, this.maxDepth);
    return this.own.withNumberFormat(s, formatCode);
  }

  /** Main's styles.xml with what was added to it, or null when nothing was. */
  changedXml(): string | null {
    const changed = [this.importer, this.own].find((importer) => importer?.changed);
    return changed ? changed.xml() : null;
  }

  /**
   * The draft's cells of one sheet by key, in the draft's rows given, when
   * their styles can be copied at all. Only the rows a patch reads are kept:
   * a sheet's every cell is several times the size of its text (review 8, item 7).
   */
  async cellsOf(
    sheetName: string | undefined,
    rows: ReadonlySet<number>,
  ): Promise<Map<string, XmlCell>> {
    const cells = new Map<string, XmlCell>();
    const path = this.pkg && sheetName ? this.pkg.sheetPaths.get(sheetName) : undefined;
    if (!this.pkg || !path || !rows.size || !(this.sameTable || this.importer)) return cells;
    const sheet = new WorksheetText(await partText(this.pkg.zip, path), this.maxDepth);
    for (const row of sheet.rows() ?? []) {
      if (!rows.has(row.r)) continue;
      for (const cell of row.cells) cells.set(cellKey(cell.r, cell.c), cell);
    }
    return cells;
  }

  /** Main's default format made the draft's (the merge decided so: cell-format.ts). */
  importDefault(): void {
    this.importer?.importDefault();
  }

  /** The style index to write in Main's package for a draft cell with this attribute text. */
  styleIndex(attrText: string): string | undefined {
    const index = styleIndexOf(attrText);
    if (this.sameTable) return index;
    return this.importer?.importXf(index);
  }
}

/** An array formula's range from its first cell and the ref it is stored with. */
function arrayRange(
  cell: XmlCell,
  ref: string | undefined,
): { r1: number; c1: number; r2: number; c2: number } {
  if (!ref) return { r1: cell.r, c1: cell.c, r2: cell.r, c2: cell.c };
  const range = parseRange(ref);
  return { r1: range.r1, c1: range.c1, r2: range.r2, c2: range.c2 };
}

/** The positions of a range, row by row. */
function cellsOf(range: {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}): Array<[number, number]> {
  const out: Array<[number, number]> = [];
  for (let r = range.r1; r <= range.r2; r++)
    for (let c = range.c1; c <= range.c2; c++) out.push([r, c]);
  return out;
}

/** Everything needed to write the <sheetData> of one sheet. */
interface SheetPatch {
  planSheet: PlanSheet;
  /** Main's rows as stored in its package */
  rows: XmlRow[];
  mainSheet: SheetModel;
  result: SheetModel;
  draftCells: Map<string, XmlCell>;
  draftStyles: DraftStyles;
  /** cells whose draft formatting could not be copied */
  skippedStyles: number;
  /** the workbook counts dates from 1904 */
  date1904: boolean;
  /** how Main's rows and columns move, on a sheet whose rows or columns did */
  moves?: { rows: AxisMap; cols: AxisMap; shift: (formula: string) => string };
}

/** A cell to rewrite in place: its content in the result, and a new style index when one applies. */
interface WantedCell {
  cell: CellModel | undefined;
  /** the style index to write; null: none (the default format), and no element when the cell is empty */
  styleAttr?: string | null;
  /** a number format the cell's own style is given (a date typed into a cell without a date format) */
  numFmt?: string;
}

/** The number format a rewritten cell needs that its style does not give it: a typed date's or time's. */
function typedDateFormat(
  before: CellModel | undefined,
  after: CellModel | undefined,
): string | undefined {
  if (after?.formula || !after?.numFmt || !TYPED_FORMATS.has(after.numFmt)) return undefined;
  if (before?.numFmt === after.numFmt) return undefined;
  const value = after.value;
  const dated =
    typeof value === 'number' || (!!value && typeof value === 'object' && 'date' in value);
  return dated ? after.numFmt : undefined;
}

type WantedCells = Map<number, Map<number, WantedCell>>;

function isWanted(wanted: WantedCells, r: number, c: number): boolean {
  return wanted.get(r)?.has(c) ?? false;
}

function want(wanted: WantedCells, r: number, c: number, cell: WantedCell): void {
  let row = wanted.get(r);
  if (!row) {
    row = new Map();
    wanted.set(r, row);
  }
  row.set(c, cell);
}

/**
 * A formula whose value is Main's, kept: marked not recalculated, or with no
 * value at all (`<v/>` as ExcelJS reads it, which recalculation never
 * gives). Main's cell element byte for byte, with the result's formula (an
 * empty cached text stays as Main wrote it). Undefined otherwise, for cellXml
 * to write.
 */
function staleXml(
  address: string,
  cell: CellModel | undefined,
  keep: string,
  existing: XmlCell | undefined,
  main: CellModel | undefined,
): string | undefined {
  if (
    !(cell?.stale || cell?.value === null) ||
    !cell.formula ||
    !existing ||
    !main?.formula ||
    cell.array
  )
    return undefined;
  // both are formulas: their values compared as a formula's
  if (typeof main.value !== typeof cell.value || !sameComputed(main.value, cell.value))
    return undefined;
  if (keep !== existing.attrText || existing.formulaText === null) return undefined;
  if (existing.formulaAttribute('t') !== undefined) return undefined;
  return existing.moved({ address, formulaText: cell.formula });
}

/** Whether the merged cell needs rewriting at all (a different cached type alone does not count for a constant). */
function sameCellContent(before: CellModel | undefined, after: CellModel | undefined): boolean {
  const beforeEmpty = isEmptyCell(before);
  const afterEmpty = isEmptyCell(after);
  if (beforeEmpty || afterEmpty || !before || !after) return beforeEmpty && afterEmpty;
  if ((before.formula ?? '') !== (after.formula ?? '')) return false;
  // the same formula: its value at Excel's digits; two constants: the same number only
  if (before.formula) return sameComputed(before.value, after.value);
  if (typeof before.value !== typeof after.value) return false;
  return sameConstant(before.value, after.value) && sameRuns(before.runs, after.runs);
}

/** The style index of each of Main's cells as written, by `r:c` (none for the default). */
function stylesWritten(rows: XmlRow[]): Map<string, string> {
  const out = new Map<string, string>();
  for (const row of rows)
    for (const cell of row.cells) {
      const s = styleIndexOf(cell.attrText);
      if (s !== undefined && s !== '0') out.set(cellKey(cell.r, cell.c), s);
    }
  return out;
}

/** The cells of a sheet whose rows did not move that differ from Main's, by row and column. */
function wantedCells(sheet: SheetPatch): WantedCells {
  const wanted: WantedCells = new Map();
  const { mainSheet, result, planSheet } = sheet;
  const keys = new Set([...Object.keys(mainSheet.cells), ...Object.keys(result.cells)]);
  let styles: Map<string, string> | undefined;
  // places whose format is the draft's, an empty cell's included (cell-format.ts)
  for (const [key, source] of Object.entries(planSheet.styleFrom))
    if (source.side === 'branch') keys.add(key);
  for (const key of keys) {
    const before = mainSheet.cells[key];
    const after = result.cells[key];
    const { r, c } = splitCellKey(key);
    const styleSource = planSheet.styleFrom[key];
    // the merge decided the format is the draft's (cell-format.ts): its style, or none where it has no cell
    const draftFormat = styleSource?.side === 'branch';
    const sameContent = sameCellContent(before, after);
    if (sameContent && !draftFormat) continue;
    let styleAttr: string | null | undefined;
    if (draftFormat) {
      const draftCell = sheet.draftCells.get(cellKey(styleSource.r, styleSource.c));
      // a style the importer cannot place falls back to the default style
      styleAttr = draftCell ? (sheet.draftStyles.styleIndex(draftCell.attrText) ?? '0') : null;
      if (styleAttr === '0') styleAttr = null;
      // the same style index Main's cell has: nothing to write
      styles ??= stylesWritten(sheet.rows);
      if (sameContent && (styleAttr ?? undefined) === styles.get(key)) continue;
    }
    const numFmt = draftFormat ? undefined : typedDateFormat(before, after);
    want(wanted, r, c, { cell: after, styleAttr, ...(numFmt ? { numFmt } : {}) });
  }
  return wanted;
}

/**
 * Patch only the cells that changed, on a sheet whose rows did not move.
 * Returns the new <sheetData> content, null when nothing changed, or a
 * refusal when a changed cell is part of an array formula.
 */
function patchCells(sheet: SheetPatch): string | null | PatchRefusal {
  const wanted = wantedCells(sheet);
  // a touched cell inside a shared-formula group: write the whole group out explicitly
  const sharedGroups = new Map<string, XmlCell[]>();
  // arrays whose formula is written again over the same range: their dynamic-array mark stays
  const arrays = new Set<string>();
  for (const row of sheet.rows) {
    for (const cell of row.cells) {
      const formula = formulaInfo(cell);
      if (formula?.type === 'array') {
        const range = arrayRange(cell, formula.ref);
        const touched = cellsOf(range).some(([r, c]) => isWanted(wanted, r, c));
        if (touched) {
          // the result holds the array over the same range: written again, every cell of it
          const now = sheet.result.cells[cellKey(cell.r, cell.c)];
          if (
            !now?.array ||
            (now.spill ?? toA1(cell.r, cell.c)) !== (formula.ref ?? toA1(cell.r, cell.c))
          )
            return refuse(
              `an array formula on “${sheet.planSheet.name}” changed its range or stopped being one`,
            );
          for (const [r, c] of cellsOf(range))
            if (!isWanted(wanted, r, c))
              want(wanted, r, c, { cell: sheet.result.cells[cellKey(r, c)] });
          arrays.add(cellKey(cell.r, cell.c));
        }
      }
      if (formula?.type !== 'shared' || formula.si === undefined) continue;
      const members = sharedGroups.get(formula.si);
      if (members) members.push(cell);
      else sharedGroups.set(formula.si, [cell]);
    }
  }
  for (const members of sharedGroups.values()) {
    if (!members.some((member) => isWanted(wanted, member.r, member.c))) continue;
    for (const member of members) {
      if (isWanted(wanted, member.r, member.c)) continue;
      want(wanted, member.r, member.c, { cell: sheet.result.cells[cellKey(member.r, member.c)] });
    }
  }
  if (!wanted.size) return null;

  const rowsByNumber = new Map(sheet.rows.map((row) => [row.r, row]));
  const rowNumbers = [...new Set([...rowsByNumber.keys(), ...wanted.keys()])];
  rowNumbers.sort((x, y) => x - y);
  const out: string[] = [];
  for (const r of rowNumbers) {
    const row = rowsByNumber.get(r);
    const wantedHere = wanted.get(r);
    if (!wantedHere) {
      if (row) out.push(row.raw);
      continue;
    }
    const cells = new Map<number, string>();
    const existingAt = new Map<number, XmlCell>();
    for (const cell of row?.cells ?? []) {
      cells.set(cell.c, cell.raw);
      existingAt.set(cell.c, cell);
    }
    for (const [c, { cell, styleAttr, numFmt }] of wantedHere) {
      const existing = existingAt.get(c);
      // the formula changed: dynamic-array metadata no longer applies, unless it is still the same array
      const still = arrays.has(cellKey(r, c));
      let keep = setAttribute(existing?.attrText ?? '', 'vm', null);
      if (!still) keep = setAttribute(keep, 'cm', null);
      if (styleAttr !== undefined) keep = setAttribute(keep, 's', styleAttr);
      // an empty cell with the default format is no cell at all
      if (styleAttr === null && isEmptyCell(cell) && !still) {
        cells.delete(c);
        continue;
      }
      const dated = numFmt && sheet.draftStyles.withNumberFormat(styleIndexOf(keep), numFmt);
      if (dated) keep = setAttribute(keep, 's', dated);
      cells.set(
        c,
        staleXml(toA1(r, c), cell, keep, existing, sheet.mainSheet.cells[cellKey(r, c)]) ??
          cellXml(toA1(r, c), cell, keep, sheet.date1904),
      );
    }
    const ordered = [...cells.entries()];
    ordered.sort((x, y) => x[0] - y[0]);
    const body = ordered.map(([, xml]) => xml).join('');
    out.push(
      rowXml(
        rowAttributes(
          row?.attrText ?? '',
          r,
          ordered.map(([c]) => c),
        ),
        body,
      ),
    );
  }
  return out.join('');
}

/** Columns that have a style source on each result row (an inserted row is styled like its source row even before it has values). */
function styledColumnsByRow(planSheet: PlanSheet): Map<number, number[]> {
  const columns = new Map<number, number[]>();
  for (const key of Object.keys(planSheet.styleFrom)) {
    const { r, c } = splitCellKey(key);
    const list = columns.get(r);
    if (list) list.push(c);
    else columns.set(r, [c]);
  }
  return columns;
}

/**
 * The draft's rows a patch reads cells of: those a cell takes its style from,
 * and those the draft inserted (their empty cells keep the draft's styles).
 */
function draftRowsRead(planSheet: PlanSheet): Set<number> {
  const rows = new Set<number>();
  for (const source of Object.values(planSheet.styleFrom))
    if (source.side === 'branch') rows.add(source.r);
  for (const origin of planSheet.rows)
    if (origin.main === undefined && origin.branch !== undefined) rows.add(origin.branch);
  return rows;
}

/** The draft's cells by row, for styling the empty cells of rows the draft inserted. */
function draftCellsByRow(draftCells: Map<string, XmlCell>): Map<number, XmlCell[]> {
  const rows = new Map<number, XmlCell[]>();
  for (const cell of draftCells.values()) {
    const list = rows.get(cell.r);
    if (list) list.push(cell);
    else rows.set(cell.r, [cell]);
  }
  return rows;
}

/** The result's columns that hold a cell, by row. */
function filledColumnsByRow(sheet: SheetModel): Map<number, number[]> {
  const columns = new Map<number, number[]>();
  for (const cell of Object.values(sheet.cells)) {
    const list = columns.get(cell.r);
    if (list) list.push(cell.c);
    else columns.set(cell.r, [cell.c]);
  }
  return columns;
}

/**
 * Regenerate the <sheetData> of a sheet whose rows moved. Each cell keeps the
 * style index it had in Main. A row the draft inserted keeps the styles of
 * its cells in the draft, empty ones included; it takes its row formatting,
 * and the style of any other column, from the nearest Main row above it.
 * Every step is linear in the rows and the cells, never in the positions.
 */
/** A row tag's own settings: its height, hiding, grouping and borders (row-attributes.ts). */
const LINE_SETTINGS = ROW_SETTINGS.filter((name) => name !== 's' && name !== 'customFormat');

/** A row tag's attributes less its own settings (`LINE_SETTINGS`). */
function withoutLineSettings(attrText: string): string {
  let out = attrText;
  for (const name of LINE_SETTINGS) out = setAttribute(out, name, null);
  return out;
}

function regenerateRows(sheet: SheetPatch): string | PatchRefusal {
  const { planSheet, result } = sheet;
  const moved = movedMainCells(sheet);
  if (!(moved instanceof Map)) return moved;
  const { rows: rowMoves, cols } = must(
    sheet.moves,
    'a sheet whose rows or columns moved has its moves',
  );
  // Main's column of each of the result's (none for a column the draft inserted); past the
  // columns the merge placed, Main's columns moved as the last did
  const mainColumns = planSheet.cols.map((origin) => origin.main);
  const lastPlaced = planSheet.cols.reduce<{ main: number; at: number }>(
    (last, origin, i) => (origin.main === undefined ? last : { main: origin.main, at: i + 1 }),
    { main: 0, at: 0 },
  );
  const mainColumnOf = (c: number): number | undefined =>
    c <= mainColumns.length ? mainColumns[c - 1] : c - lastPlaced.at + lastPlaced.main;
  /** Main's cells of a row where the result has them: columns deleted are left out */
  const placed = (row: XmlRow | undefined): number[] =>
    (row?.cells ?? []).flatMap((cell) => cols.get(cell.c) ?? []);
  /** the style index of the cell of Main's row in the result's column `c` */
  const styleAt = (row: XmlRow | undefined, c: number): string | undefined => {
    const at = mainColumnOf(c);
    return at === undefined ? undefined : styleIndexAt(row, at);
  };
  const mainRows = new Map(sheet.rows.map((row) => [row.r, row]));
  const styledColumns = styledColumnsByRow(planSheet);
  const filledColumns = filledColumnsByRow(result);
  const draftRows = draftCellsByRow(sheet.draftCells);
  const draftColumns = mergedIndex(planSheet.cols, 'branch');
  const out: string[] = [];
  // a row's spans stay only where Main's columns are where they were
  const columnsKept = planSheet.cols.every((origin, i) => origin.main === i + 1);
  // the nearest Main row at or above the current one, carried down the sheet; above the
  // first, the first's cells give an inserted row their styles (Excel formats it as the row below)
  const firstMain = planSheet.rows.find((origin) => origin.main !== undefined)?.main;
  const below = firstMain === undefined ? undefined : mainRows.get(firstMain);
  let template: XmlRow | undefined;
  let aboveFirst = true;
  planSheet.rows.forEach((origin, index) => {
    const r = index + 1;
    if (origin.main !== undefined) {
      template = mainRows.get(origin.main);
      aboveFirst = false;
    }
    const isNewRow = origin.main === undefined;
    const columns = new Set(filledColumns.get(r) ?? []);
    for (const c of placed(template)) columns.add(c);
    if (isNewRow && aboveFirst) for (const c of placed(below)) columns.add(c);
    // a place whose format the merge decided, on any row (a format the draft gave an empty cell)
    for (const c of styledColumns.get(r) ?? []) columns.add(c);
    if (isNewRow) {
      const draftRow = origin.branch === undefined ? undefined : draftRows.get(origin.branch);
      for (const cell of draftRow ?? []) {
        const c = cell.c < draftColumns.length ? draftColumns[cell.c] : 0;
        if (c) columns.add(c);
      }
    }
    const cellsOut: string[] = [];
    const written: number[] = [];
    const ordered = [...columns];
    ordered.sort((x, y) => x - y);
    for (const c of ordered) {
      const key = cellKey(r, c);
      const styleSource = planSheet.styleFrom[key];
      let style = isNewRow ? undefined : styleAt(template, c);
      // a draft cell with no style index has the default style, not the Main row's above
      let draftDefault = false;
      if (styleSource?.side === 'branch') {
        const draftCell = sheet.draftCells.get(cellKey(styleSource.r, styleSource.c));
        if (draftCell) {
          style = sheet.draftStyles.styleIndex(draftCell.attrText) ?? style;
          draftDefault = styleIndexOf(draftCell.attrText) === undefined;
        } else {
          // the draft has no cell there: it has the default format (a cell cleared with its format)
          style = undefined;
          draftDefault = true;
        }
      } else if (isNewRow && styleSource?.side === 'main') {
        style = styleIndexAt(mainRows.get(styleSource.r), styleSource.c);
      } else if (isNewRow && !styleSource && origin.branch !== undefined) {
        // an empty cell of a row the draft inserted: its style in the draft's own XML
        const draftCol = planSheet.cols[c - 1]?.branch;
        const draftCell =
          draftCol === undefined
            ? undefined
            : sheet.draftCells.get(cellKey(origin.branch, draftCol));
        if (draftCell) {
          style = sheet.draftStyles.styleIndex(draftCell.attrText) ?? style;
          draftDefault = styleIndexOf(draftCell.attrText) === undefined;
        }
      }
      const asWritten = isNewRow || styleSource?.side === 'branch' ? undefined : moved.get(key);
      if (asWritten !== undefined) {
        cellsOut.push(asWritten);
        written.push(c);
        continue;
      }
      if (style === undefined && isNewRow && !draftDefault)
        style = aboveFirst ? styleAt(below, c) : template && styleAt(template, c);
      const cell = result.cells[key];
      if (!cell && style === undefined) continue;
      written.push(c);
      cellsOut.push(
        cellXml(toA1(r, c), cell, style !== undefined ? ` s="${style}"` : '', sheet.date1904),
      );
    }
    if (!cellsOut.length && !template) return;
    // a row the draft's file adds takes the style of Main's row above, not its height, hiding
    // or grouping: those are the row's own, which the settings merge brings from the draft. A
    // row inserted with no draft file (an edit) takes them all, as Excel's Insert does
    const fromDraft = isNewRow && origin.branch !== undefined && sheet.draftStyles.pkg !== null;
    const attrText = fromDraft
      ? withoutLineSettings(template?.attrText ?? '')
      : (template?.attrText ?? '');
    out.push(
      rowXml(rowAttributes(attrText, r, columnsKept ? written : undefined), cellsOut.join('')),
    );
  });
  // Main's rows past the last one the merge placed hold only formatting: they move with the rows above
  for (const row of sheet.rows) {
    const r = rowMoves.get(row.r);
    if (r === null || r <= planSheet.rows.length) continue;
    const cellsOut = placed(row).flatMap((c) => moved.get(cellKey(r, c)) ?? []);
    out.push(
      rowXml(
        rowAttributes(row.attrText, r, columnsKept ? row.cells.map((cell) => cell.c) : undefined),
        cellsOut.join(''),
      ),
    );
  }
  return out.join('');
}

const RANGE = /^([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?$/;

/** A range's corners: top, left, bottom, right. */
function rangeCorners(parsed: RegExpExecArray): [number, number, number, number] {
  const top = Number(parsed[2]);
  const left = lettersToCol(parsed[1]);
  return [
    top,
    left,
    parsed[4] === undefined ? top : Number(parsed[4]),
    parsed[3] === undefined ? left : lettersToCol(parsed[3]),
  ];
}

/** A range written from its corners, one cell as one address. */
const spanText = (
  top: number,
  left: number,
  bottom: number,
  right: number,
  one: boolean,
): string => (one ? toA1(top, left) : `${toA1(top, left)}:${toA1(bottom, right)}`);

/** A range moved with its rows and columns; 'cut' when the move changes its size (lines inserted or deleted inside it). */
function movedSpan(ref: string, rows: AxisMap, cols: AxisMap): string | 'cut' | null {
  const parsed = RANGE.exec(ref);
  if (!parsed) return null;
  const [top, left, bottom, right] = rangeCorners(parsed);
  const [newTop, newLeft, newBottom, newRight] = [
    rows.get(top),
    cols.get(left),
    rows.get(bottom),
    cols.get(right),
  ];
  if (newTop === null || newLeft === null || newBottom === null || newRight === null) return 'cut';
  if (newBottom - newTop !== bottom - top || newRight - newLeft !== right - left) return 'cut';
  return spanText(newTop, newLeft, newBottom, newRight, parsed[3] === undefined);
}

/** A shared formula's range moved: from its first surviving row and column to its last. */
function sharedSpan(ref: string, rows: AxisMap, cols: AxisMap): string | null {
  const parsed = RANGE.exec(ref);
  if (!parsed) return null;
  const [top, left, bottom, right] = rangeCorners(parsed);
  const newTop = rows.rangeStart(top, bottom);
  const newBottom = rows.rangeEnd(top, bottom);
  const newLeft = cols.rangeStart(left, right);
  const newRight = cols.rangeEnd(left, right);
  if (newTop === null || newBottom === null || newLeft === null || newRight === null) return null;
  return spanText(newTop, newLeft, newBottom, newRight, parsed[3] === undefined);
}

/**
 * Main's cells whose content the merge left as Main had it (formulas moved
 * with their rows), as written in Main's file and moved: by result key.
 * What the engine does not model (an array or data table, cm and vm, a
 * shared group, attributes it has never seen) travels with the cell. A row
 * edit that cuts an array formula or a data table is refused, as Excel
 * refuses it; a shared group whose cells no longer follow its first one is
 * written out cell by cell.
 */
function movedMainCells(sheet: SheetPatch): Map<string, string> | PatchRefusal {
  const out = new Map<string, string>();
  const moves = must(sheet.moves, 'a sheet whose rows or columns moved has its moves');
  const { rows, cols, shift } = moves;
  const { mainSheet, result, planSheet } = sheet;
  // the cells to copy, and how each moves
  const kept: Array<{ cell: XmlCell; key: string; move: CellMove; after: CellModel | undefined }> =
    [];
  const groups = new Map<
    string,
    { sig: string | null; expand: boolean; members: number[]; lostRef?: string }
  >();
  for (const row of sheet.rows) {
    const r = rows.get(row.r);
    if (r === null) continue;
    for (const cell of row.cells) {
      const c = cols.get(cell.c);
      if (c === null) continue;
      const key = cellKey(r, c);
      const before = mainSheet.cells[cellKey(row.r, cell.c)];
      const after = result.cells[key];
      const move: CellMove = { address: toA1(r, c) };
      if (isEmptyCell(before) || isEmptyCell(after)) {
        if (isEmptyCell(before) && isEmptyCell(after) && !cell.formula)
          kept.push({ cell, key, move, after });
        continue;
      }
      if (!before || !after) continue;
      const expected = before.formula === undefined ? undefined : shift(before.formula);
      if (after.formula !== expected) continue;
      if (expected === undefined) {
        if (typeof before.value === typeof after.value && sameConstant(before.value, after.value))
          kept.push({ cell, key, move, after });
        continue;
      }
      // a value recalculated to something else; the same value is left as written (<v/> included)
      const value = valueParts(after.value, true, sheet.date1904);
      const cached = cell.cached;
      // a number (a date among them, as its serial) the same as written, however written
      const sameNumber =
        (value.type ?? 'n') === 'n' &&
        (cached.type ?? 'n') === 'n' &&
        cached.text.trim() !== '' &&
        value.text.trim() !== '' &&
        Number(cached.text) === Number(value.text);
      // a value marked not recalculated is Excel's, kept as written
      // (no value at all is the one Excel left empty, as ExcelJS reads `<v/>`: kept too)
      if (
        !after.stale &&
        after.value !== null &&
        !sameNumber &&
        (value.text !== cached.text || (value.type ?? 'n') !== (cached.type ?? 'n'))
      )
        move.value = value;
      const info = cell.formula;
      const text = cell.formulaText;
      if (text !== null) move.formulaText = shift(text);
      const at = `“${planSheet.name}”!${toA1(row.r, cell.c)}`;
      if ((info?.type === 'array' || info?.type === 'dataTable') && info.ref !== undefined) {
        const span = movedSpan(info.ref, rows, cols);
        if (span === 'cut')
          return refuse(
            `a row or column edit cuts the ${info.type === 'array' ? 'array formula' : 'data table'} at ${at}`,
          );
        if (span === null) return refuse(`the formula at ${at} has a range Excel does not write`);
        move.formulaAttributes = { ref: span };
      }
      if (info?.type === 'dataTable') {
        for (const input of ['r1', 'r2']) {
          const given = cell.formulaAttribute(input);
          if (given === undefined) continue;
          const shifted = shift(given);
          if (shifted.includes('#REF!'))
            return refuse(`a row or column edit deletes an input cell of the data table at ${at}`);
          (move.formulaAttributes ??= {})[input] = shifted;
        }
      }
      if (info?.type === 'shared' && info.si !== undefined) {
        let group = groups.get(info.si);
        if (!group) {
          group = { sig: null, expand: false, members: [] };
          groups.set(info.si, group);
        }
        group.members.push(kept.length);
        const sig = relativeSignature(after.formula ?? '', r, c);
        if (group.sig === null) group.sig = sig;
        else if (group.sig !== sig) group.expand = true;
        if (info.ref !== undefined) {
          const span = sharedSpan(info.ref, rows, cols);
          if (span === null) group.expand = true;
          else move.formulaAttributes = { ref: span };
        }
      }
      kept.push({ cell, key, move, after });
    }
  }
  // a group whose first cell is gone, or whose cells no longer follow it, is written out
  for (const row of sheet.rows) {
    const rowKept = rows.get(row.r) !== null;
    for (const cell of row.cells)
      if (
        !(rowKept && cols.get(cell.c) !== null) &&
        cell.formula?.type === 'shared' &&
        cell.formula.ref !== undefined &&
        cell.formula.si !== undefined
      ) {
        const group = groups.get(cell.formula.si);
        if (group) group.lostRef = cell.formula.ref;
      }
  }
  for (const [si, group] of groups) {
    // the group's first cell went with its row: the next one carries the formula, as Excel does
    if (group.lostRef !== undefined && !group.expand && group.members.length) {
      const span = sharedSpan(group.lostRef, rows, cols);
      const first = kept[group.members[0]];
      if (span !== null) {
        first.move.formulaElement = `<f t="shared" ref="${span}" si="${escapeXml(si)}">${escapeXml(first.after?.formula ?? '')}</f>`;
        continue;
      }
      group.expand = true;
    }
    if (!group.expand) continue;
    for (const index of group.members) {
      const entry = kept[index];
      entry.move.formulaElement = `<f>${escapeXml(entry.after?.formula ?? '')}</f>`;
    }
  }
  for (const { cell, key, move } of kept) out.set(key, cell.moved(move));
  return out;
}

/** The children of <workbook> that come before <calcPr>, in schema order. */
const BEFORE_CALC_PR = [
  'fileVersion',
  'fileSharing',
  'workbookPr',
  'workbookProtection',
  'bookViews',
  'sheets',
  'functionGroups',
  'externalReferences',
  'definedNames',
];

/**
 * What refers to Main's sheets moved or renamed, by their names in Main's
 * file (lower-cased): the sheets whose rows move, and a sheet renamed in
 * place with its rows where they were, whose references take its new name.
 */
function referenceTransforms(
  plan: MergePlan,
  moved: Map<string, SheetTransform>,
): Map<string, SheetTransform> {
  const out = new Map(moved);
  for (const planSheet of plan.sheets) {
    const mainName = mainNameOf(planSheet);
    if (planSheet.name === mainName || out.has(mainName.toLowerCase())) continue;
    out.set(mainName.toLowerCase(), {
      newName: planSheet.name,
      rows: AxisMap.identity(),
      cols: AxisMap.identity(),
    });
  }
  return out;
}

/** The document properties part that lists the sheets' names. */
const APP_PART = 'docProps/app.xml';

/** The workbook's <sheet> elements given their merged names (Main's name → the new one). */
function renamedSheets(
  workbookXml: string,
  renames: Map<string, string>,
  maxDepth: number,
): string {
  if (!renames.size) return workbookXml;
  const part = new XmlText(workbookXml, ['workbook', 'sheets', 'sheet'], maxDepth);
  const splices: Splice[] = [];
  for (const element of part.named('sheet')) {
    const name = part.attribute(element, 'name');
    const to = name === undefined ? undefined : renames.get(name);
    if (to !== undefined) splices.push(part.setAttribute(element, 'name', to));
  }
  return splices.length ? part.spliced(splices) : workbookXml;
}

/**
 * The sheet names the document properties list (TitlesOfParts), renamed: a
 * sheet's own title, the first of each (a workbook name may be spelled the
 * same), and the names scoped to it, listed as `Sheet!Name` (eleventh
 * review, minor).
 */
function renamedTitles(appXml: string, renames: Map<string, string>): string {
  let out = appXml;
  for (const [from, to] of renames) {
    const was = `<vt:lpstr>${escapeXml(from)}</vt:lpstr>`;
    const at = out.indexOf(was);
    if (at >= 0)
      out = `${out.slice(0, at)}<vt:lpstr>${escapeXml(to)}</vt:lpstr>${out.slice(at + was.length)}`;
    const scoped = `<vt:lpstr>${escapeXml(quoteSheetName(from))}!`;
    out = out.split(scoped).join(`<vt:lpstr>${escapeXml(quoteSheetName(to))}!`);
  }
  return out;
}

/**
 * The sheet filter's columns renumbered after a column edit: a filtered
 * column is counted from the filter's first column (`colId`), so each
 * follows its column, and one on a deleted column goes with it. `before` is
 * the sheet as Main wrote it, whose filter's first column the count started
 * from; `xml` the patched sheet, whose filter's range has moved already.
 */
function filterColumnsMoved(xml: string, before: string, cols: AxisMap, maxDepth: number): string {
  const sheetFilter = (text: string) => {
    const part = new XmlText(text, ['worksheet', 'autoFilter', 'filterColumn'], maxDepth);
    const root = part.root();
    const filter = root && part.childOf(root, 'autoFilter');
    return { part, filter, ref: filter && part.attribute(filter, 'ref') };
  };
  const was = sheetFilter(before);
  const now = sheetFilter(xml);
  if (!was.ref || !now.filter || !now.ref) return xml;
  const left = parseRange(was.ref.replaceAll('$', '')).c1;
  const newLeft = parseRange(now.ref.replaceAll('$', '')).c1;
  const splices: Splice[] = [];
  for (const column of now.part.childrenOf(now.filter, 'filterColumn')) {
    const colId = Number(now.part.attribute(column, 'colId'));
    if (!Number.isInteger(colId) || colId < 0) continue;
    const moved = cols.get(left + colId);
    if (moved === null) splices.push({ from: column.start, to: column.end, text: '' });
    else if (moved - newLeft !== colId)
      splices.push(now.part.setAttribute(column, 'colId', String(moved - newLeft)));
  }
  return splices.length ? now.part.spliced(splices) : xml;
}

/** A pivot cache's worksheet sources that read a renamed sheet, given its new name. */
function renamedPivotSources(xml: string, renames: Map<string, string>, maxDepth: number): string {
  const part = new XmlText(xml, ['*:pivotCacheDefinition', '*:worksheetSource'], maxDepth);
  const splices: Splice[] = [];
  for (const source of part.named('*:worksheetSource')) {
    const sheet = part.attribute(source, 'sheet');
    const to = [...renames].find(([from]) => from.toLowerCase() === sheet?.toLowerCase())?.[1];
    if (to !== undefined) splices.push(part.setAttribute(source, 'sheet', to));
  }
  return splices.length ? part.spliced(splices) : xml;
}

/** Ask Excel to recalculate on open (the cached values of untouched formulas may be stale). */
export function requestFullCalculation(workbookXml: string, maxDepth: number): string {
  const part = new XmlText(workbookXml, ['workbook', 'calcPr', ...BEFORE_CALC_PR], maxDepth);
  const root = part.root();
  if (root?.name !== 'workbook') return workbookXml;
  const calcPr = part.childOf(root, 'calcPr');
  if (calcPr) return part.spliced([part.setAttribute(calcPr, 'fullCalcOnLoad', '1')]);
  // a new <calcPr> goes after the last child the schema puts before it
  const before = root.children.filter(
    (child) => child.level === root.level + 1 && BEFORE_CALC_PR.includes(child.name),
  );
  const text = '<calcPr fullCalcOnLoad="1"/>';
  const last = before.at(-1);
  return part.spliced([last ? { from: last.end, to: last.end, text } : part.appendTo(root, text)]);
}

/** A part with the children of its root that `drop` picks removed. */
function withoutChildren(
  xml: string,
  rootName: string,
  childName: string,
  drop: (attributes: Record<string, string>) => boolean,
  maxDepth: number,
): string {
  const part = new XmlText(xml, [rootName, childName], maxDepth);
  const root = part.root();
  if (root?.name !== rootName) return xml;
  const splices: Splice[] = part
    .childrenOf(root, childName)
    .filter((child) => drop(part.attributes(child)))
    .map((child) => ({ from: child.start, to: child.end, text: '' }));
  return splices.length ? part.spliced(splices) : xml;
}

/** Remove the calculation chain, which no longer matches the formulas; returns the parts touched. */
async function dropCalcChain(pkg: XlsxPackage, maxDepth: number): Promise<string[]> {
  const { zip } = pkg;
  const chain = Object.keys(zip.files).find((path) => CALC_CHAIN_PART.test(path));
  if (!chain) return [];
  zip.remove(chain);
  const contentTypes = await partText(zip, '[Content_Types].xml');
  zip.file(
    '[Content_Types].xml',
    withoutChildren(
      contentTypes,
      'Types',
      'Override',
      (override) => resolveTarget('', override.PartName ?? '') === chain,
      maxDepth,
    ),
  );
  const relsPath = relsPathFor(pkg.workbookPath);
  const rels = await partText(zip, relsPath);
  const dir = folderOf(pkg.workbookPath);
  zip.file(
    relsPath,
    withoutChildren(
      rels,
      'Relationships',
      'Relationship',
      (relationship) => resolveTarget(dir, relationship.Target ?? '') === chain,
      maxDepth,
    ),
  );
  return [chain, '[Content_Types].xml', relsPath];
}

/** Row transforms (Main's rows -> the result's) of the sheets whose rows moved, by lower-cased name. */
/** A sheet's name in Main's file: what Main's formulas and parts call it. */
const mainNameOf = (planSheet: PlanSheet): string =>
  must(planSheet.mainName, `the sheet “${planSheet.name}” is Main's`);

/**
 * How Main's lines of one axis move into the result, or undefined when they
 * stay: lines added after Main's last move nothing (a drawing whose edge lies
 * in one stays where it is, as in the draft's own file); lines deleted at the
 * end move nothing either, but what pointed at them must shrink or go, so
 * those keep their map.
 */
function axisMoves(origins: Origin[], mainCount: number, planned?: number): AxisMap | undefined {
  const mainLines = origins.filter((origin) => origin.main !== undefined).length;
  const counted = Math.max(mainCount, planned ?? 0);
  if (keepsPositions(origins, 'main') && mainLines >= counted) return undefined;
  const lastMain = origins.reduce((last, origin) => Math.max(last, origin.main ?? 0), 0);
  return axisMapFromOrigins(origins, 'main', Math.max(counted, lastMain));
}

/**
 * The sheets whose rows or columns move, by their names in Main's file
 * (lower-cased). Each one's rows are written again (regenerateRows), its
 * columns' settings moved, and what refers to them is moved.
 */
function rowTransforms(plan: MergePlan, mainModel: WorkbookModel): Map<string, SheetTransform> {
  const transforms = new Map<string, SheetTransform>();
  for (const planSheet of plan.sheets) {
    const mainSheet = must(
      mainModel.sheets.find((sheet) => sheet.name === planSheet.mainName),
      `Main's model has the sheet “${planSheet.mainName}”`,
    );
    const rows = axisMoves(planSheet.rows, mainSheet.rowCount, planSheet.mainLength);
    const cols = axisMoves(planSheet.cols, mainSheet.colCount);
    if (!rows && !cols) continue;
    transforms.set(mainNameOf(planSheet).toLowerCase(), {
      newName: planSheet.name,
      rows: rows ?? AxisMap.identity(),
      cols: cols ?? AxisMap.identity(),
    });
  }
  return transforms;
}

const TABLE = /\/table$/;
const COMMENTS = /\/(comments|threadedComment)$/;
const LEGACY_DRAWING = /\/vmlDrawing$/;
const PIVOT_TABLE = /\/pivotTable$/;

/**
 * Move what a restructured sheet's own parts store about its rows: its
 * tables, notes and threaded comments, the legacy drawing that shows notes
 * and controls, and the pivot tables placed on it. Returns the parts
 * touched, or why one cannot be moved.
 */
async function shiftSheetParts(
  zip: JSZip,
  sheetPath: string,
  sheet: string,
  rows: AxisMap,
  shiftRefs: ShiftRefs,
  maxDepth: number,
  cols: AxisMap = AxisMap.identity(),
  /** the table columns the draft inserted, which Main's tables gain */
  inserted?: ColumnSource,
): Promise<{ touched: string[] } | { refusal: string; change?: string }> {
  const touched: string[] = [];
  for (const rel of await readRels(zip, sheetPath, maxDepth)) {
    if (!isInternalTarget(rel.mode) || !rel.type) continue;
    const path = resolveTarget(folderOf(sheetPath), rel.target);
    const text = await zip.file(path)?.async('string');
    if (text === undefined) continue;
    let shifted: string;
    if (TABLE.test(rel.type)) {
      const table = shiftTable(text, sheet, rows, shiftRefs, maxDepth, cols, inserted);
      if ('refusal' in table) return table;
      shifted = table.xml;
    } else if (PIVOT_TABLE.test(rel.type)) {
      const pivot = shiftPivotTable(text, sheet, rows, shiftRefs, maxDepth, cols);
      if ('refusal' in pivot) return pivot;
      shifted = pivot.xml;
    } else if (COMMENTS.test(rel.type)) shifted = shiftComments(text, sheet, shiftRefs, maxDepth);
    else if (LEGACY_DRAWING.test(rel.type)) shifted = shiftLegacyDrawing(text, rows, cols);
    else continue;
    if (shifted === text) continue;
    zip.file(path, shifted);
    touched.push(path);
  }
  return { touched };
}

/** Shift the anchors in the drawings of a restructured sheet; returns the parts touched. */
async function shiftDrawings(
  zip: JSZip,
  sheetPath: string,
  drawingIds: string[],
  rows: AxisMap,
  maxDepth: number,
  cols: AxisMap = AxisMap.identity(),
): Promise<string[]> {
  if (!drawingIds.length) return [];
  const touched: string[] = [];
  const rels = await readRels(zip, sheetPath, maxDepth);
  for (const id of drawingIds) {
    const rel = rels.find((candidate) => candidate.id === id);
    if (!rel) continue;
    const drawingPath = resolveTarget(folderOf(sheetPath), rel.target);
    const drawingXml = await zip.file(drawingPath)?.async('string');
    if (!drawingXml) continue;
    const shifted = shiftDrawingAnchors(drawingXml, rows, maxDepth, cols);
    if (shifted === drawingXml) continue;
    zip.file(drawingPath, shifted);
    touched.push(drawingPath);
  }
  return touched;
}

export async function patchXlsx(input: PatchInput): Promise<PatchResult | PatchRefusal> {
  const pkg = await openPackage(input.main, input.limits);
  if (!pkg) return refuse('the package layout was not recognised');
  const { zip } = pkg;
  const draftStyles = await DraftStyles.open(zip, input.branch, input.limits);
  const refusal = planRefusal(input.plan, pkg, !!input.branchModel && !!draftStyles.pkg);
  if (refusal) return refusal;
  // Main's sheets, as they are patched; the sheets the draft added are brought in below
  const plan = { ...input.plan, sheets: input.plan.sheets.filter((ps) => ps.kind !== 'branch') };
  const addedSheets = input.plan.sheets.filter((planSheet) => planSheet.kind === 'branch');
  if (input.plan.formats?.default === 'branch') draftStyles.importDefault();

  const notices: string[] = [];
  const lost: string[] = [];
  const touched: string[] = [];
  const restructured: string[] = [];
  // the sheets whose rows move, and everything that refers to a sheet moved or renamed
  const moved = rowTransforms(plan, input.mainModel);
  const transforms = referenceTransforms(plan, moved);
  const renames = new Map(
    plan.sheets
      .filter((planSheet) => planSheet.name !== planSheet.mainName)
      .map((planSheet) => [mainNameOf(planSheet), planSheet.name] as const),
  );
  // every range stored outside the cells (names, rules, print areas, filters, chart series)
  // covers the records it covered, as the merge read it (range-records.ts, must 3)
  const shiftRefs: ShiftRefs = (text, ownSheet) =>
    recordsFormula(text, ownSheet, (name) => transforms.get(name.toLowerCase()));
  const sheetPathOf = (planSheet: PlanSheet): string =>
    must(
      planSheet.mainName && pkg.sheetPaths.get(planSheet.mainName),
      `Main's package has the sheet “${planSheet.mainName}”`,
    );

  // the sheets the draft added: its part, with Main's style indexes and its strings in the cells,
  // patched below like Main's own against the draft's sheet
  const workbookBefore = await partText(zip, pkg.workbookPath);
  const addedElements = new Map<string, string>();
  const addedPaths = new Map<string, string>();
  for (const planSheet of addedSheets) {
    const draftName = must(planSheet.branchName, 'a sheet the draft added has its name there');
    if (moved.has(planSheet.name.toLowerCase()) || renames.has(planSheet.name))
      return refuse(`the draft added a sheet “${planSheet.name}” under a name Main’s sheets use`);
    const built = await addedSheetXml(
      must(draftStyles.pkg, 'the draft’s package'),
      draftName,
      (index) => draftStyles.styleIndex(`s="${index}"`),
      input.limits.depth,
      new Set(
        await Promise.all(
          [...pkg.sheetPaths.values()].map(async (path) =>
            sheetCodeName(await zip.file(path)?.async('nodebuffer')),
          ),
        ).then((codes) => codes.filter((code) => code !== undefined)),
      ),
    );
    if ('refusal' in built)
      return refuse(built.refusal, 'adding a sheet with drawings, notes or tables');
    const added = await addSheetPart(
      zip,
      pkg.workbookPath,
      workbookBefore + [...addedElements.values()].join(''),
      planSheet.name,
      built.xml,
      input.limits.depth,
    );
    if ('refusal' in added) return refuse(added.refusal);
    addedElements.set(planSheet.name, added.element);
    addedPaths.set(planSheet.name, added.path);
    for (const item of added.touched) touched.push(item);
  }

  let readSinceCollected = 0;
  for (const planSheet of [...plan.sheets, ...addedSheets]) {
    // the last sheets' text and rows are garbage by now: collected before the next is read, so
    // a workbook of several large sheets does not hold them all at once (recalcXlsx's worst
    // workbook peaked about 190 MB lower, the seventeenth round's memory headroom)
    if (readSinceCollected > COLLECT_AFTER) {
      collectGarbage();
      readSinceCollected = 0;
    }
    const isAdded = planSheet.kind === 'branch';
    const path = isAdded
      ? must(addedPaths.get(planSheet.name), 'an added sheet has its part')
      : sheetPathOf(planSheet);
    const sheetXml = await partText(zip, path);
    readSinceCollected += sheetXml.length;
    const worksheet = new WorksheetText(sheetXml, input.limits.depth);
    if (!worksheet.child('sheetData'))
      return refuse(`could not read the cells of “${planSheet.name}”`);
    const rows = worksheet.rows();
    if (!rows) return refuse(`unusual cell markup on “${planSheet.name}”`);
    const mainName = isAdded ? planSheet.name : mainNameOf(planSheet);
    const transform = isAdded ? undefined : moved.get(mainName.toLowerCase());
    const sheet: SheetPatch = {
      date1904: !!input.mainModel.date1904,
      planSheet,
      rows,
      // an added sheet's cells as its part holds them: the draft's
      mainSheet: must(
        isAdded
          ? input.branchModel?.sheets.find((candidate) => candidate.name === planSheet.branchName)
          : input.mainModel.sheets.find((candidate) => candidate.name === planSheet.mainName),
        `the sheet “${planSheet.name}” is in the model of the file its part comes from`,
      ),
      result: must(
        input.model.sheets.find((candidate) => candidate.name === planSheet.name),
        `the result has the sheet “${planSheet.name}”`,
      ),
      draftCells: await draftStyles.cellsOf(planSheet.branchName, draftRowsRead(planSheet)),
      draftStyles,
      skippedStyles: 0,
    };
    let inner: string | null;
    if (transform) {
      restructured.push(planSheet.name);
      sheet.moves = {
        rows: transform.rows,
        cols: transform.cols,
        shift: (text) => shiftRefs(text, mainName),
      };
      const regenerated = regenerateRows(sheet);
      if (typeof regenerated !== 'string') return regenerated;
      inner = regenerated;
    } else {
      const patched = patchCells(sheet);
      if (patched !== null && typeof patched !== 'string') return patched;
      // a sheet whose cells are as they were still holds references to the sheets whose rows moved
      if (patched === null && !transforms.size) {
        if (isAdded) touched.push(path);
        continue;
      }
      inner = patched;
    }
    if (sheet.skippedStyles) {
      const cells = sheet.skippedStyles === 1 ? 'cell' : 'cells';
      const said = `${sheet.skippedStyles} ${cells} on “${planSheet.name}” kept Main’s formatting because the draft’s style table differs.`;
      notices.push(said);
      // the draft's formatting of those cells is not in the file: lost, as the sweep counts it
      lost.push(said);
    }
    const splices =
      inner === null
        ? []
        : [must(worksheet.sheetDataSplice(inner), 'the sheet has its <sheetData>')];
    // every sheet's rules, links and extensions: one that names a moved sheet moves with it
    if (transforms.size) {
      const shifted = sheetRangeSplices(worksheet, mainName, shiftRefs);
      if (!shifted) return refuse(`a formula on “${planSheet.name}” is stored in an unusual form`);
      for (const item of shifted) splices.push(item);
      // extended conditional formats and data validation, sparklines; embedded objects and controls
      const extended = extensionSplices(sheetXml, mainName, shiftRefs, input.limits.depth);
      if (!extended)
        return refuse(`an extended rule on “${planSheet.name}” is stored in an unusual form`);
      for (const item of extended) splices.push(item);
      if (transform)
        splices.push(
          ...objectAnchorSplices(sheetXml, transform.rows, input.limits.depth, transform.cols),
        );
    }
    if (inner !== null) {
      const dimension = worksheet.dimensionSplice(sheet.result, transform !== undefined);
      if (dimension) splices.push(dimension);
    }
    if (!splices.length) {
      if (isAdded) touched.push(path);
      continue;
    }
    let patchedXml = worksheet.part.spliced(splices);
    // each column's own settings move with it; a deleted column's go
    if (transform && !transform.cols.isIdentity()) {
      const columns = movedColumnAttributes(sheetXml, transform.cols);
      for (const c of columns.keys()) if (c > MAX_COL) columns.delete(c);
      const placed = withColumnAttributes(patchedXml, columns);
      if (placed === null)
        return refuse(`could not move the column settings of “${planSheet.name}”`);
      patchedXml = filterColumnsMoved(placed, sheetXml, transform.cols, input.limits.depth);
    }
    // as bytes: the spliced text holds pieces of the sheet's whole text until it is written
    zip.file(path, Buffer.from(patchedXml, 'utf8'));
    touched.push(path);
    if (transform) {
      touched.push(
        ...(await shiftDrawings(
          zip,
          path,
          worksheet.drawingIds(),
          transform.rows,
          input.limits.depth,
          transform.cols,
        )),
      );
      // a column the draft inserted inside a table: the draft's definition of it
      const draftPkg = draftStyles.pkg;
      const draftPath = planSheet.branchName
        ? draftPkg?.sheetPaths.get(planSheet.branchName)
        : undefined;
      const inserted =
        draftPkg && draftPath && !transform.cols.isIdentity()
          ? columnSource(
              planSheet,
              {
                main: tablesOnSheet(pkg.verified, path, input.limits.depth),
                branch: tablesOnSheet(draftPkg.verified, draftPath, input.limits.depth),
              },
              'main',
            )
          : undefined;
      const parts = await shiftSheetParts(
        zip,
        path,
        mainName,
        transform.rows,
        shiftRefs,
        input.limits.depth,
        transform.cols,
        inserted,
      );
      if ('refusal' in parts) return refuse(parts.refusal, parts.change);
      for (const item of parts.touched) touched.push(item);
    }
  }

  // default deny: whatever refers to the moved rows in a place the shift does not cover is named
  const movedInMain = plan.sheets
    .filter((planSheet) => moved.has(mainNameOf(planSheet).toLowerCase()))
    .map(mainNameOf);
  const unshifted = unshiftedReferences(
    pkg.verified,
    pkg.workbookPath,
    pkg.sheetPaths,
    movedInMain,
  );
  if (unshifted.length) notices.push(unshiftedNotice(movedInMain, unshifted));

  // the pivot caches the moved sheets feed
  for (const path of Object.keys(zip.files)) {
    if (!PIVOT_CACHE_PART.test(path)) continue;
    for (const name of movedInMain) {
      const cacheXml = await partText(zip, path);
      const shifted = shiftPivotCache(cacheXml, name, shiftRefs, input.limits.depth);
      if ('refusal' in shifted) return refuse(shifted.refusal, shifted.change);
      if (shifted.xml === cacheXml) continue;
      zip.file(path, shifted.xml);
      touched.push(path);
    }
    if (renames.size) {
      const cacheXml = await partText(zip, path);
      const renamed = renamedPivotSources(cacheXml, renames, input.limits.depth);
      if (renamed !== cacheXml) {
        zip.file(path, renamed);
        touched.push(path);
      }
    }
  }

  const stylesXml = draftStyles.changedXml();
  if (stylesXml !== null) {
    zip.file(STYLES_PART, stylesXml);
    touched.push(STYLES_PART);
  }

  // references to moved rows stored outside the sheets: charts and defined names
  if (transforms.size) {
    for (const path of Object.keys(zip.files)) {
      if (!CHART_PART.test(path)) continue;
      const chartXml = await partText(zip, path);
      const shifted = shiftChartFormulas(chartXml, shiftRefs, input.limits.depth);
      if (shifted === null) return refuse('a chart series is stored in an unusual form');
      if (shifted === chartXml) continue;
      zip.file(path, shifted);
      touched.push(path);
    }
  }
  // the formulas of tables on sheets whose rows did not move (those of moved sheets moved with them)
  if (transforms.size) {
    for (const planSheet of plan.sheets) {
      if (moved.has(mainNameOf(planSheet).toLowerCase())) continue;
      const path = sheetPathOf(planSheet);
      for (const rel of await readRels(zip, path, input.limits.depth)) {
        if (!isInternalTarget(rel.mode) || !TABLE.test(rel.type ?? '')) continue;
        const target = resolveTarget(folderOf(path), rel.target);
        const text = await zip.file(target)?.async('string');
        if (text === undefined) continue;
        const shifted = shiftTableFormulas(
          text,
          mainNameOf(planSheet),
          shiftRefs,
          input.limits.depth,
        );
        if (shifted === null) return refuse('a table formula is stored in an unusual form');
        if (shifted === text) continue;
        zip.file(target, shifted);
        touched.push(target);
      }
    }
  }
  // form controls' links, on any sheet: the cell a control sets and the range it lists
  if (transforms.size) {
    for (const planSheet of plan.sheets) {
      const path = sheetPathOf(planSheet);
      for (const rel of await readRels(zip, path, input.limits.depth)) {
        if (!isInternalTarget(rel.mode) || !CONTROL.test(rel.type ?? '')) continue;
        const target = resolveTarget(folderOf(path), rel.target);
        const text = await zip.file(target)?.async('string');
        if (text === undefined) continue;
        const shifted = shiftControlFormulas(text, mainNameOf(planSheet), shiftRefs);
        if (shifted === text) continue;
        zip.file(target, shifted);
        touched.push(target);
      }
    }
  }
  const originalWorkbookXml = await partText(zip, pkg.workbookPath);
  let workbookXml = originalWorkbookXml;
  if (transforms.size) {
    const shifted = shiftDefinedNames(workbookXml, shiftRefs, input.limits.depth);
    if (shifted === null) return refuse('a defined name is stored in an unusual form');
    workbookXml = shifted;
  }
  // Main's sheets the merge removed, with what only they hold; the rest in the merged order (by
  // Main's names), then a sheet renamed in place: in the workbook and in the document properties
  const order = plan.sheets.map(mainNameOf);
  const slots: SheetSlot[] = input.plan.sheets.map((planSheet) =>
    planSheet.kind === 'branch'
      ? { element: must(addedElements.get(planSheet.name), 'an added sheet has its element') }
      : mainNameOf(planSheet),
  );
  const titles = input.plan.sheets.map((planSheet) =>
    planSheet.kind === 'branch' ? planSheet.name : mainNameOf(planSheet),
  );
  const removed = pkg.order
    .filter((name) => !order.includes(name))
    .map((name) => ({
      name,
      path: must(pkg.sheetPaths.get(name), 'a sheet of Main’s has a part'),
    }));
  const taken = await removeSheetParts(zip, pkg.workbookPath, removed, input.limits.depth);
  if ('refusal' in taken) return refuse(taken.refusal, 'deleting a sheet another part refers to');
  for (const item of taken.touched) touched.push(item);
  const ordered = sheetsInOrder(workbookXml, slots, input.limits.depth);
  if (ordered !== null) workbookXml = ordered;
  const reordered = ordered !== null;
  workbookXml = renamedSheets(workbookXml, renames, input.limits.depth);
  if (renames.size || reordered) {
    const appXml = await zip.file(APP_PART)?.async('string');
    const inOrder =
      appXml === undefined || !reordered ? appXml : titlesInOrder(appXml, pkg.order, titles);
    const renamed = inOrder === undefined ? undefined : renamedTitles(inOrder, renames);
    if (renamed !== undefined && renamed !== appXml) {
      zip.file(APP_PART, renamed);
      touched.push(APP_PART);
    }
  }
  if (touched.length || renames.size || reordered) {
    workbookXml = requestFullCalculation(workbookXml, input.limits.depth);
    for (const item of await dropCalcChain(pkg, input.limits.depth)) touched.push(item);
  }
  if (workbookXml !== originalWorkbookXml) {
    zip.file(pkg.workbookPath, workbookXml);
    touched.push(pkg.workbookPath);
  }
  const buffer = await pkg.verified.write(zip);
  return { ok: true, buffer, touched: [...new Set(touched)], restructured, notices, lost };
}
