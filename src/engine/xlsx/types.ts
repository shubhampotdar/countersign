import type { WorkbookResidue } from './residue';
import type { RichRun } from './rich-text';
/**
 * Normalised, JSON-serialisable model of an .xlsx workbook.
 * Rows and columns are 1-based, like Excel.
 */

/** A constant or a cached formula result. Dates are ISO strings; the file stores them as Excel serial numbers. */
export type CellValue = null | number | string | boolean | { error: string } | { date: string };

export interface CellModel {
  r: number;
  c: number;
  /** Formula text without the leading "=" (undefined for constant cells). */
  formula?: string;
  /** Constant value, or cached result for formula cells. */
  value: CellValue;
  /** Excel number format code, e.g. '#,##0.00' or '0.0%'. */
  numFmt?: string;
  /**
   * A constant string's rich text: its runs, each with a font of its own (rich-text.ts). Part of
   * the cell's content, with its value; absent for plain text.
   */
  runs?: RichRun[];
  /** Display text (value formatted with numFmt). Filled by the parser. */
  text?: string;
  /** Short fingerprint of visual style (font/fill/border/alignment), used for format-change detection. */
  styleKey?: string;
  /** An array formula (entered with Ctrl+Shift+Enter): the engine does not evaluate it as one. */
  array?: true;
  /** An array formula's range when it fills more than its own cell ("B1:B3"): the cells it spills into hold its values. */
  spill?: string;
  /**
   * Not recalculated: the value is the one Excel stored, and a change may have
   * made it out of date, because the engine cannot compute this formula
   * (recalc.ts). Never read from a file; set by a recalculation.
   */
  stale?: true;
}

export interface SheetModel {
  name: string;
  hidden?: boolean;
  rowCount: number;
  colCount: number;
  /** Keyed by `${r}:${c}` */
  cells: Record<string, CellModel>;
  colWidths?: Record<number, number>;
  merges?: string[];
  /** how a hidden sheet is hidden: 'veryHidden' sheets are shown only through VBA */
  state?: 'hidden' | 'veryHidden';
  /** cell notes (Excel's legacy comments) as their text, keyed by `${r}:${c}` */
  notes?: Record<string, string>;
  /** who wrote each note, keyed as `notes`; absent where the file names no one */
  noteAuthors?: Record<string, string>;
  /** data validation, one item per rule */
  validations?: RangeItem[];
  /** conditional formats, one item per range and its rules */
  conditionalFormats?: RangeItem[];
}

/**
 * A rule over cells (data validation, conditional format). `sig` is the rule
 * as written with its range left out and its format written out in full, so
 * two versions' rules are the same when their `sig`s are.
 */
export interface RangeItem {
  /** the cells, as Excel writes them: ranges separated by spaces, e.g. "A1:A10 C3" */
  ref: string;
  /** the rule for a person, e.g. "Whole number greater than 0" */
  text: string;
  sig: string;
  /** the rule's element as written, its range left out */
  xml: string;
  /** conditional formats: the <dxf> format of each rule that has one, as written in the styles part */
  dxfs?: string[];
}

/** A defined name: a name for a range, a constant or a formula. */
export interface DefinedNameModel {
  name: string;
  /** the sheet the name belongs to, when it is local to one */
  scope?: string;
  /** what it refers to, without the leading "=" */
  formula: string;
  hidden?: boolean;
}

export interface WorkbookModel {
  sheets: SheetModel[];
  /** defined names in the order the workbook lists them, Excel's own (_xlnm.*) included */
  names?: DefinedNameModel[];
  /** dates are counted from 1904 (workbookPr date1904), as Excel for the Mac once saved them */
  date1904?: boolean;
  /**
   * Excel computes with the numbers as their cells show them (calcPr
   * fullPrecision="0", precision as displayed), which the engine does not:
   * the formulas a change reaches keep Excel's values, marked
   */
  precisionAsDisplayed?: boolean;
  /**
   * the file asks to be recalculated when it is opened (calcPr
   * fullCalcOnLoad): every file the engine writes does, and Excel drops the
   * request when it recalculates and saves. On a file from elsewhere its
   * stored values may be out of date (RECALC_ON_OPEN_NOTICE).
   */
  recalcOnOpen?: true;
  /**
   * what the package holds beyond cells, counted by kind ("charts": 2), from
   * parts.ts; set when read from a file, absent from models built otherwise
   */
  parts?: Record<string, number>;
  /**
   * what the package holds beyond the model, for the diff to compare after
   * the models (residue.ts); set when read from a file
   */
  residue?: WorkbookResidue;
  /**
   * when this file is a merge's output: what the draft changed outside the
   * cells that the file does not hold, each saying which side was kept
   * (unmodelled.ts); the "Nothing is lost in writing" check fails for each
   */
  unmerged?: string[];
  /** a file the engine wrote: faults Excel would repair in it, which none it was written from had (common/written-faults.ts); a merge's self-check fails on them */
  faults?: string[];
  /**
   * the workbook's tables (Insert > Table) and where each is, when read from a
   * file: what a formula naming a table's columns reads (recalc.ts)
   */
  tables?: TableRange[];
  /**
   * the cells the file writes, empty ones with only a format included, when
   * more than the model holds: the merge budget counts them (mergeSize), as
   * the reader holds each (review 9, item 10)
   */
  writtenCells?: number;
  /** with `faults`: the change the merge cannot carry yet, and what to do instead (common/written-faults.ts, cannotMergeYet); the self-check's first line */
  wayThrough?: string;
}

/** Said of a file from elsewhere that asks to be recalculated on opening (`recalcOnOpen`). */
export const RECALC_ON_OPEN_NOTICE =
  'This file asks Excel to recalculate it when it is opened, so the values it stores may be out of date until it is opened and saved in Excel.';

export const cellKey = (r: number, c: number): string => `${r}:${c}`;

/** A sheet's cells grouped by row and by column, built once for questions asked many times. */
export interface SheetLines {
  rows: Map<number, CellModel[]>;
  cols: Map<number, CellModel[]>;
}

function addTo(map: Map<number, CellModel[]>, at: number, cell: CellModel): void {
  const list = map.get(at);
  if (list) list.push(cell);
  else map.set(at, [cell]);
}

export function linesOf(sheet: SheetModel): SheetLines {
  const lines: SheetLines = { rows: new Map(), cols: new Map() };
  for (const cell of cellList(sheet)) {
    addTo(lines.rows, cell.r, cell);
    addTo(lines.cols, cell.c, cell);
  }
  return lines;
}

const orderedLines = new WeakMap<SheetModel, SheetLines>();

/**
 * A sheet's cells by row and by column, each line in position order, built
 * once per sheet. For questions about a line, which would otherwise walk
 * every position of it: a row reaching column XFD has 16,384. The sheet must
 * not change after the first call, as models read from a file never do.
 */
export function orderedLinesOf(sheet: SheetModel): SheetLines {
  let lines = orderedLines.get(sheet);
  if (!lines) {
    lines = linesOf(sheet);
    for (const row of lines.rows.values()) row.sort((x, y) => x.c - y.c);
    for (const col of lines.cols.values()) col.sort((x, y) => x.r - y.r);
    orderedLines.set(sheet, lines);
  }
  return lines;
}

/** The cells of one row or column, in position order. */
export function cellsOnLine(sheet: SheetModel, axis: 'row' | 'col', index: number): CellModel[] {
  const lines = orderedLinesOf(sheet);
  return (axis === 'row' ? lines.rows : lines.cols).get(index) ?? [];
}

/**
 * Whether a row or column holds something: a formula or a value. A line of
 * formatting alone is empty. Past the end of the data an empty line is not a
 * line (align.ts pastTheEnd; the merge's appended lines, merge-axis.ts).
 */
export function lineHolds(sheet: SheetModel, axis: 'row' | 'col', index: number): boolean {
  return cellsOnLine(sheet, axis, index).some((cell) => !isEmptyCell(cell));
}

/** A table and the cells it covers, its header and total rows included. */
/**
 * A workbook as the engine computes with it: every field that decides a value
 * is there, so a model built by hand from parts (`{ sheets: [] }`) is not one.
 * Models read from a file are; a model derived from another goes through
 * `withSheets`, and one from elsewhere through `complete`.
 */
export interface Workbook extends WorkbookModel {
  date1904: boolean;
  precisionAsDisplayed: boolean;
  tables: TableRange[];
}

/** Whether a model has every field that decides a value. */
export const isComplete = (model: WorkbookModel): model is Workbook =>
  model.date1904 !== undefined && model.precisionAsDisplayed !== undefined && !!model.tables;

/** A model given from elsewhere (another track, a test), its deciding fields filled in as absent means. */
export function complete(model: WorkbookModel): Workbook {
  if (isComplete(model)) return model;
  return {
    ...model,
    date1904: model.date1904 ?? false,
    precisionAsDisplayed: model.precisionAsDisplayed ?? false,
    tables: model.tables ?? [],
  };
}

/** A model derived from `from`: its sheets replaced, everything else carried. */
export function withSheets(from: Workbook, sheets: SheetModel[]): Workbook {
  return { ...from, sheets };
}

export interface TableRange {
  name: string;
  sheet: string;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
  /** each column’s name, from the first column: what Sales[Amt] reads (reads.ts) */
  columns?: string[];
  /** the table's id and each column's, in the order of `columns`: Excel keeps them through a rename (renames.ts) */
  id?: string;
  columnIds?: string[];
  /** rows of headers at the top (0 or 1) and of totals at the bottom (0 or 1) */
  headerRows?: number;
  totalsRows?: number;
}

/** A cell somewhere in a workbook. */
export interface Pos {
  sheet: string;
  r: number;
  c: number;
}

/** A cell's key across sheets: `sheet|r|c`, the sheet lower-cased as Excel ignores its case. */
export function positionKey(sheet: string, r: number, c: number): string {
  return `${sheet.toLowerCase()}|${r}|${c}`;
}

/** The row and column of a key made by `cellKey`. */
export function splitCellKey(key: string): { r: number; c: number } {
  const colon = key.indexOf(':');
  return { r: Number(key.slice(0, colon)), c: Number(key.slice(colon + 1)) };
}

export function getCell(sheet: SheetModel, r: number, c: number): CellModel | undefined {
  return sheet.cells[cellKey(r, c)];
}

/** No formula and no value: Excel shows nothing, so neither does a diff or a merge. */
export function isEmptyCell(cell: Pick<CellModel, 'formula' | 'value'> | undefined): boolean {
  if (!cell) return true;
  if (cell.formula) return false;
  return cell.value === null || cell.value === '';
}

/**
 * The cell lists made during a read-only pass (`listingCells`), by cell
 * record, and each record with its list in the order made: undefined outside
 * one.
 */
interface CellListing {
  byCells: WeakMap<SheetModel['cells'], CellModel[]>;
  made: Array<[SheetModel['cells'], CellModel[]]>;
}

let cellLists: CellListing | undefined;

/**
 * A sheet's cells as a list, to be read and not changed. Within
 * `listingCells` each sheet's list is made once: a workbook at the merge
 * budget holds 300,000 cells, and listing them again for each of the passes
 * recalculation makes over each version cost seconds in one merge (bar case
 * merge-budget-rebuild).
 */
export function cellList(sheet: Pick<SheetModel, 'cells'>): CellModel[] {
  if (!cellLists) return Object.values(sheet.cells);
  let list = cellLists.byCells.get(sheet.cells);
  if (!list) {
    list = Object.values(sheet.cells);
    cellLists.byCells.set(sheet.cells, list);
    cellLists.made.push([sheet.cells, list]);
  }
  return list;
}

/** Thrown when a cell record listed in a `listingCells` pass was written during it. */
export class ListedCellsWritten extends Error {
  constructor() {
    super('Engine invariant broken: a cell was written during a pass that lists each sheet once');
    this.name = 'ListedCellsWritten';
  }
}

/** Whether a cell record still holds exactly the cells, in the order, of the list made of it. */
function stillListed(cells: SheetModel['cells'], list: readonly CellModel[]): boolean {
  let i = 0;
  for (const key in cells) if (cells[key] !== list[i++]) return false;
  return i === list.length;
}

/**
 * Runs `pass` with each sheet's cell list made once (`cellList`). Only a pass
 * that writes no cell into a record it reads (it makes new records and new
 * sheets) and that runs to its end without waiting may run so. Every list is
 * checked against its record at the end: a cell written, added or removed in
 * one during the pass refuses the pass's result (`ListedCellsWritten`), so
 * no listing outlives a write.
 */
export function listingCells<T>(pass: () => T): T {
  if (cellLists) return pass();
  const scope: CellListing = { byCells: new WeakMap(), made: [] };
  cellLists = scope;
  let result: T;
  try {
    result = pass();
  } finally {
    cellLists = undefined;
  }
  for (const [cells, list] of scope.made)
    if (!stillListed(cells, list)) throw new ListedCellsWritten();
  return result;
}
