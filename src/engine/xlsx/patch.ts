/**
 * Lossless writer: patch Main's original .xlsx package instead of regenerating it.
 *
 * - Every zip entry we do not need to touch is copied byte for byte (charts,
 *   drawings, pivot tables, images, macros, styles, shared strings, themes...).
 * - Sheets whose rows did not move: only the changed <c> elements are rewritten.
 * - Sheets where rows were inserted or deleted (and that use only supported
 *   features): <sheetData> is regenerated with each cell keeping its original
 *   style index, and every address stored elsewhere in that sheet (merged
 *   cells, conditional formats, data validation, hyperlinks, autofilter,
 *   drawing anchors) plus chart series and defined names pointing at it are
 *   shifted the same way Excel would (shift-refs.ts).
 * - calcChain.xml is dropped and Excel is asked to recalculate on open.
 *
 * Anything we cannot patch safely (sheets added/removed/renamed, columns
 * inserted/deleted, tables, comments, array formulas, x14 extensions on a
 * restructured sheet...) returns a reason, and the caller falls back to the
 * ExcelJS rebuild, which is reported to the user.
 */
import type JSZip from 'jszip';
import type { Package } from '../common/archive';
import type { Limits } from '../common/limits';
import { must } from '../common/must';
import { XmlText, type Splice } from '../common/xml-edit';
import { toA1 } from './a1';
import { AxisMap, transformFormula, type SheetTransform } from './formula';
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
  axisMapFromOrigins,
  isIdentityAxis,
  keepsPositions,
  mergedIndex,
  type MergePlan,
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
  type XmlCell,
  type XmlRow,
} from './sheet-xml';
import {
  sheetRangeSplices,
  shiftChartFormulas,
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
import { valuesEqual } from './values';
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
}
export interface PatchRefusal {
  ok: false;
  reason: string;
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
}

const PIVOT_CACHE_PART = /pivotCacheDefinition\d*\.xml$/;
const CHART_PART = /^xl\/charts\/chart\d*\.xml$/;
const CALC_CHAIN_PART = /calcChain\.xml$/;

/** Style table of a package. */
const STYLES_PART = 'xl/styles.xml';

function refuse(reason: string): PatchRefusal {
  return { ok: false, reason };
}

/** The first reason the plan cannot be written by patching Main's package, if there is one. */
function planRefusal(plan: MergePlan, pkg: XlsxPackage): PatchRefusal | null {
  if (plan.sheets.length !== pkg.order.length) return refuse('sheets were added or removed');
  for (let i = 0; i < plan.sheets.length; i++) {
    const planSheet = plan.sheets[i];
    const sameSheet =
      planSheet.kind !== 'branch' &&
      planSheet.mainName === pkg.order[i] &&
      planSheet.name === planSheet.mainName;
    if (!sameSheet) return refuse('sheets were added, removed, renamed or reordered');
    // columns appended after Main's last move nothing; one inserted or deleted moves every address after it
    if (!keepsPositions(planSheet.cols, 'main'))
      return refuse(`columns were inserted or deleted on “${planSheet.name}”`);
  }
  return null;
}

/**
 * Formatting the draft changed is copied as a style index from the draft's
 * package: as it is when both style tables are identical, otherwise imported
 * into Main's style table.
 */
class DraftStyles {
  private constructor(
    readonly pkg: XlsxPackage | null,
    private readonly sameTable: boolean,
    readonly importer: StyleImporter | null,
    private readonly maxDepth = 0,
  ) {}

  static async open(
    mainZip: JSZip,
    branch: Buffer | Package | undefined,
    limits: Limits,
  ): Promise<DraftStyles> {
    const pkg = branch ? await openPackage(branch, limits) : null;
    if (!pkg) return new DraftStyles(null, false, null);
    const depth = limits.depth;
    const mainStyles = await mainZip.file(STYLES_PART)?.async('nodebuffer');
    const branchStyles = await pkg.zip.file(STYLES_PART)?.async('nodebuffer');
    if (!mainStyles || !branchStyles) return new DraftStyles(pkg, false, null, depth);
    if (mainStyles.equals(branchStyles)) return new DraftStyles(pkg, true, null, depth);
    const importer = new StyleImporter(
      mainStyles.toString('utf8'),
      branchStyles.toString('utf8'),
      limits.depth,
    );
    return new DraftStyles(pkg, false, importer, depth);
  }

  /** The draft's cells of one sheet by key, when their styles can be copied at all. */
  async cellsOf(sheetName: string | undefined): Promise<Map<string, XmlCell>> {
    const cells = new Map<string, XmlCell>();
    const path = this.pkg && sheetName ? this.pkg.sheetPaths.get(sheetName) : undefined;
    if (!this.pkg || !path || !(this.sameTable || this.importer)) return cells;
    const sheet = new WorksheetText(await partText(this.pkg.zip, path), this.maxDepth);
    for (const row of sheet.rows() ?? [])
      for (const cell of row.cells) cells.set(cellKey(cell.r, cell.c), cell);
    return cells;
  }

  /** The style index to write in Main's package for a draft cell with this attribute text. */
  styleIndex(attrText: string): string | undefined {
    const index = styleIndexOf(attrText);
    if (this.sameTable) return index;
    return this.importer?.importXf(index);
  }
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
}

/** A cell to rewrite in place: its content in the result, and a new style index when one applies. */
interface WantedCell {
  cell: CellModel | undefined;
  styleAttr?: string;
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

/** Whether the merged cell needs rewriting at all (a different cached type alone does not count for a constant). */
function sameCellContent(before: CellModel | undefined, after: CellModel | undefined): boolean {
  const beforeEmpty = isEmptyCell(before);
  const afterEmpty = isEmptyCell(after);
  if (beforeEmpty || afterEmpty || !before || !after) return beforeEmpty && afterEmpty;
  if ((before.formula ?? '') !== (after.formula ?? '')) return false;
  if (typeof before.value !== typeof after.value)
    return before.formula ? valuesEqual(before.value, after.value) : false;
  return valuesEqual(before.value, after.value);
}

function formatChanged(before: CellModel | undefined, after: CellModel | undefined): boolean {
  return (
    (after?.numFmt ?? '') !== (before?.numFmt ?? '') ||
    (after?.styleKey ?? '') !== (before?.styleKey ?? '')
  );
}

/** The cells of a sheet whose rows did not move that differ from Main's, by row and column. */
function wantedCells(sheet: SheetPatch): WantedCells {
  const wanted: WantedCells = new Map();
  const { mainSheet, result, planSheet } = sheet;
  const keys = new Set([...Object.keys(mainSheet.cells), ...Object.keys(result.cells)]);
  for (const key of keys) {
    const before = mainSheet.cells[key];
    const after = result.cells[key];
    const { r, c } = splitCellKey(key);
    const styleSource = planSheet.styleFrom[key];
    const draftFormat = styleSource?.side === 'branch' && formatChanged(before, after);
    if (sameCellContent(before, after) && !draftFormat) continue;
    let styleAttr: string | undefined;
    if (draftFormat) {
      const draftCell = sheet.draftCells.get(cellKey(styleSource.r, styleSource.c));
      // a style the importer cannot place falls back to the default style
      if (draftCell) styleAttr = sheet.draftStyles.styleIndex(draftCell.attrText) ?? '0';
      else sheet.skippedStyles++;
    }
    want(wanted, r, c, { cell: after, styleAttr });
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
  for (const row of sheet.rows) {
    for (const cell of row.cells) {
      const formula = formulaInfo(cell);
      if (formula?.type === 'array' && isWanted(wanted, cell.r, cell.c))
        return refuse(`an array formula on “${sheet.planSheet.name}” changed`);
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
    for (const [c, { cell, styleAttr }] of wantedHere) {
      const existing = existingAt.get(c);
      // the formula changed: dynamic-array metadata no longer applies
      let keep = setAttribute(setAttribute(existing?.attrText ?? '', 'cm', null), 'vm', null);
      if (styleAttr !== undefined) keep = setAttribute(keep, 's', styleAttr);
      cells.set(c, cellXml(toA1(r, c), cell, keep, sheet.date1904));
    }
    const ordered = [...cells.entries()];
    ordered.sort((x, y) => x[0] - y[0]);
    const body = ordered.map(([, xml]) => xml).join('');
    out.push(rowXml(rowAttributes(row?.attrText ?? '', r), body));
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
function regenerateRows(sheet: SheetPatch): string {
  const { planSheet, result } = sheet;
  const mainRows = new Map(sheet.rows.map((row) => [row.r, row]));
  const styledColumns = styledColumnsByRow(planSheet);
  const filledColumns = filledColumnsByRow(result);
  const draftRows = draftCellsByRow(sheet.draftCells);
  const draftColumns = mergedIndex(planSheet.cols, 'branch');
  const out: string[] = [];
  // the nearest Main row at or above the current one, carried down the sheet
  let template: XmlRow | undefined;
  planSheet.rows.forEach((origin, index) => {
    const r = index + 1;
    if (origin.main !== undefined) template = mainRows.get(origin.main);
    const isNewRow = origin.main === undefined;
    const columns = new Set(filledColumns.get(r) ?? []);
    for (const cell of template?.cells ?? []) columns.add(cell.c);
    if (isNewRow) {
      for (const c of styledColumns.get(r) ?? []) columns.add(c);
      const draftRow = origin.branch === undefined ? undefined : draftRows.get(origin.branch);
      for (const cell of draftRow ?? []) {
        const c = cell.c < draftColumns.length ? draftColumns[cell.c] : 0;
        if (c) columns.add(c);
      }
    }
    const cellsOut: string[] = [];
    const ordered = [...columns];
    ordered.sort((x, y) => x - y);
    for (const c of ordered) {
      const key = cellKey(r, c);
      const styleSource = planSheet.styleFrom[key];
      let style = isNewRow ? undefined : styleIndexAt(template, c);
      if (styleSource?.side === 'branch') {
        const draftCell = sheet.draftCells.get(cellKey(styleSource.r, styleSource.c));
        if (draftCell) style = sheet.draftStyles.styleIndex(draftCell.attrText) ?? style;
        else if (isNewRow && result.cells[key]) sheet.skippedStyles++;
      } else if (isNewRow && styleSource?.side === 'main') {
        style = styleIndexAt(mainRows.get(styleSource.r), styleSource.c);
      } else if (isNewRow && !styleSource && origin.branch !== undefined) {
        // an empty cell of a row the draft inserted: its style in the draft's own XML
        const draftCol = planSheet.cols[c - 1]?.branch;
        const draftCell =
          draftCol === undefined
            ? undefined
            : sheet.draftCells.get(cellKey(origin.branch, draftCol));
        if (draftCell) style = sheet.draftStyles.styleIndex(draftCell.attrText) ?? style;
      }
      if (style === undefined && isNewRow && template) style = styleIndexAt(template, c);
      const cell = result.cells[key];
      if (!cell && style === undefined) continue;
      cellsOut.push(
        cellXml(toA1(r, c), cell, style !== undefined ? ` s="${style}"` : '', sheet.date1904),
      );
    }
    if (!cellsOut.length && !template) return;
    out.push(rowXml(rowAttributes(template?.attrText ?? '', r), cellsOut.join('')));
  });
  return out.join('');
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

/** Ask Excel to recalculate on open (the cached values of untouched formulas may be stale). */
function requestFullCalculation(workbookXml: string, maxDepth: number): string {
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
function rowTransforms(plan: MergePlan, mainModel: WorkbookModel): Map<string, SheetTransform> {
  const transforms = new Map<string, SheetTransform>();
  for (const planSheet of plan.sheets) {
    const mainSheet = must(
      mainModel.sheets.find((sheet) => sheet.name === planSheet.mainName),
      `Main's model has the sheet “${planSheet.mainName}”`,
    );
    // rows deleted at the end move nothing, but what pointed at them must shrink or go
    if (isIdentityAxis(planSheet.rows, 'main') && planSheet.rows.length >= mainSheet.rowCount)
      continue;
    const lastMainRow = planSheet.rows.reduce(
      (last, origin) => Math.max(last, origin.main ?? 0),
      0,
    );
    const mainLength = Math.max(mainSheet.rowCount, lastMainRow);
    transforms.set(planSheet.name.toLowerCase(), {
      newName: planSheet.name,
      rows: axisMapFromOrigins(planSheet.rows, 'main', mainLength),
      cols: AxisMap.identity(),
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
): Promise<{ touched: string[] } | { refusal: string }> {
  const touched: string[] = [];
  for (const rel of await readRels(zip, sheetPath, maxDepth)) {
    if (rel.mode === 'External' || !rel.type) continue;
    const path = resolveTarget(folderOf(sheetPath), rel.target);
    const text = await zip.file(path)?.async('string');
    if (text === undefined) continue;
    let shifted: string;
    if (TABLE.test(rel.type)) {
      const table = shiftTable(text, sheet, rows, shiftRefs, maxDepth);
      if ('refusal' in table) return table;
      shifted = table.xml;
    } else if (PIVOT_TABLE.test(rel.type)) {
      const pivot = shiftPivotTable(text, sheet, rows, shiftRefs, maxDepth);
      if ('refusal' in pivot) return pivot;
      shifted = pivot.xml;
    } else if (COMMENTS.test(rel.type)) shifted = shiftComments(text, sheet, shiftRefs, maxDepth);
    else if (LEGACY_DRAWING.test(rel.type)) shifted = shiftLegacyDrawing(text, rows);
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
    const shifted = shiftDrawingAnchors(drawingXml, rows, maxDepth);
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
  const plan = input.plan;
  const refusal = planRefusal(plan, pkg);
  if (refusal) return refusal;
  const draftStyles = await DraftStyles.open(zip, input.branch, input.limits);
  const notices: string[] = [];
  const touched: string[] = [];
  const restructured: string[] = [];
  const transforms = rowTransforms(plan, input.mainModel);
  const shiftRefs: ShiftRefs = (text, ownSheet) =>
    transformFormula(text, ownSheet, (name) => transforms.get(name.toLowerCase()));
  const sheetPathOf = (planSheet: PlanSheet): string =>
    must(
      planSheet.mainName && pkg.sheetPaths.get(planSheet.mainName),
      `Main's package has the sheet “${planSheet.mainName}”`,
    );

  for (const planSheet of plan.sheets) {
    const path = sheetPathOf(planSheet);
    const sheetXml = await partText(zip, path);
    const worksheet = new WorksheetText(sheetXml, input.limits.depth);
    if (!worksheet.child('sheetData'))
      return refuse(`could not read the cells of “${planSheet.name}”`);
    const rows = worksheet.rows();
    if (!rows) return refuse(`unusual cell markup on “${planSheet.name}”`);
    const transform = transforms.get(planSheet.name.toLowerCase());
    const sheet: SheetPatch = {
      date1904: !!input.mainModel.date1904,
      planSheet,
      rows,
      mainSheet: must(
        input.mainModel.sheets.find((candidate) => candidate.name === planSheet.mainName),
        `Main's model has the sheet “${planSheet.mainName}”`,
      ),
      result: must(
        input.model.sheets.find((candidate) => candidate.name === planSheet.name),
        `the result has the sheet “${planSheet.name}”`,
      ),
      draftCells: await draftStyles.cellsOf(planSheet.branchName),
      draftStyles,
      skippedStyles: 0,
    };
    let inner: string;
    if (transform) {
      restructured.push(planSheet.name);
      inner = regenerateRows(sheet);
    } else {
      const patched = patchCells(sheet);
      if (patched === null) continue;
      if (typeof patched !== 'string') return patched;
      inner = patched;
    }
    if (sheet.skippedStyles) {
      const cells = sheet.skippedStyles === 1 ? 'cell' : 'cells';
      notices.push(
        `${sheet.skippedStyles} ${cells} on “${planSheet.name}” kept Main’s formatting because the draft’s style table differs.`,
      );
    }
    const splices = [must(worksheet.sheetDataSplice(inner), 'the sheet has its <sheetData>')];
    if (transform) {
      const shifted = sheetRangeSplices(worksheet, planSheet.name, shiftRefs);
      if (!shifted) return refuse(`a formula on “${planSheet.name}” is stored in an unusual form`);
      splices.push(...shifted);
      // extended conditional formats and data validation, sparklines; embedded objects and controls
      const extended = extensionSplices(sheetXml, planSheet.name, shiftRefs, input.limits.depth);
      if (!extended)
        return refuse(`an extended rule on “${planSheet.name}” is stored in an unusual form`);
      splices.push(
        ...extended,
        ...objectAnchorSplices(sheetXml, transform.rows, input.limits.depth),
      );
    }
    const dimension = worksheet.dimensionSplice(sheet.result);
    if (dimension) splices.push(dimension);
    zip.file(path, worksheet.part.spliced(splices));
    touched.push(path);
    if (transform) {
      touched.push(
        ...(await shiftDrawings(
          zip,
          path,
          worksheet.drawingIds(),
          transform.rows,
          input.limits.depth,
        )),
      );
      const parts = await shiftSheetParts(
        zip,
        path,
        planSheet.name,
        transform.rows,
        shiftRefs,
        input.limits.depth,
      );
      if ('refusal' in parts) return refuse(parts.refusal);
      touched.push(...parts.touched);
    }
  }

  // the pivot caches the moved sheets feed
  for (const path of Object.keys(zip.files)) {
    if (!PIVOT_CACHE_PART.test(path)) continue;
    for (const name of restructured) {
      const cacheXml = await partText(zip, path);
      const shifted = shiftPivotCache(cacheXml, name, shiftRefs, input.limits.depth);
      if ('refusal' in shifted) return refuse(shifted.refusal);
      if (shifted.xml === cacheXml) continue;
      zip.file(path, shifted.xml);
      touched.push(path);
    }
  }

  if (draftStyles.importer?.changed) {
    zip.file(STYLES_PART, draftStyles.importer.xml());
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
  const originalWorkbookXml = await partText(zip, pkg.workbookPath);
  let workbookXml = originalWorkbookXml;
  if (transforms.size) {
    const shifted = shiftDefinedNames(workbookXml, shiftRefs, input.limits.depth);
    if (shifted === null) return refuse('a defined name is stored in an unusual form');
    workbookXml = shifted;
  }
  if (touched.length) {
    workbookXml = requestFullCalculation(workbookXml, input.limits.depth);
    touched.push(...(await dropCalcChain(pkg, input.limits.depth)));
  }
  if (workbookXml !== originalWorkbookXml) {
    zip.file(pkg.workbookPath, workbookXml);
    touched.push(pkg.workbookPath);
  }
  const buffer = await pkg.verified.write(zip);
  return { ok: true, buffer, touched: [...new Set(touched)], restructured, notices };
}
