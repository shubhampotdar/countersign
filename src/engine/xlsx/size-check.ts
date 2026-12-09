/**
 * Counting what a workbook declares, in the engine's one scan of its XML
 * (`common/xml-scan.ts`), before ExcelJS reads it. ExcelJS creates an object
 * for every cell of a merged range, of a data validation range and of a
 * defined name's range, a column object for every column up to the last one
 * used, and row lists as long as the last row; it checks every merged range
 * against all the others in its sheet. So a few bytes such as
 * `<mergeCell ref="A1:J1000000"/>` or `<col min="1" max="16384"/>` can cost
 * it gigabytes or minutes. All of that counts here, towards the limits on
 * cells, rows, columns and merged ranges.
 *
 * Counting fails closed. A cell reference, a range or a column bound must be
 * spelled the way Excel writes it (upper-case letters, an optional `$`,
 * digits without leading zeros, within the sheet's 16,384 columns and
 * 1,048,576 rows, no references or other characters); any other spelling is
 * refused rather than guessed at. A defined name's text is a formula, so its
 * ranges are read with ExcelJS's own code, which is what will expand them.
 *
 * The parts counted are the ones ExcelJS reads, found as ExcelJS finds them:
 * the workbook, shared strings and styles at their exact paths, and every
 * part whose path matches ExcelJS's worksheet pattern.
 */
import colCache from 'exceljs/lib/utils/col-cache';
import DefinedNameXform from 'exceljs/lib/xlsx/xform/book/defined-name-xform';
import type { ScanProfile } from '../common/archive';
import { InvalidFileError } from '../common/errors';
import { checkLimit, type Limits } from '../common/limits';
import type { XmlAttributes, XmlHandler } from '../common/xml-scan';
import { lettersToCol, MAX_COL, MAX_ROW } from './a1';

/** ExcelJS reads these parts at exactly these paths. */
export const WORKBOOK_PART = 'xl/workbook.xml';
const SHARED_STRINGS_PART = 'xl/sharedStrings.xml';
const STYLES_PART = 'xl/styles.xml';
/** ExcelJS's own pattern for worksheet parts, unanchored as it is there. */
export const WORKSHEET_PART = /xl\/worksheets\/sheet(\d+)[.]xml/;

const COLUMN = /^\$?([A-Z]{1,3})$/;
const ROW = /^\$?([1-9]\d{0,6})$/;
/** ExcelJS expands a defined name's range only when it matches this (its `rangeRegexp`). */
const EXPANDED_NAME_RANGE = /[$](\w+)[$](\d+)(:[$](\w+)[$](\d+))?/;

const unreadable = (): InvalidFileError =>
  new InvalidFileError(
    'unsafe',
    'The workbook gives a cell, range or column in a form Excel does not write, so the engine cannot tell how much it holds.',
  );

interface Cell {
  row: number;
  col: number;
}

/** A rectangle of cells; `whole` ranges (entire rows or columns) are not expanded by ExcelJS. */
interface Area {
  top: number;
  left: number;
  bottom: number;
  right: number;
  whole: boolean;
}

const DOLLAR = 0x24;
const ZERO = 0x30;
const NINE = 0x39;
const LETTER_A = 0x41;
const LETTER_Z = 0x5a;

/**
 * A whole number as Excel writes a row or column bound (no sign, no leading
 * zero, at most seven digits), from `from` to the end of `text`; -1 for
 * anything else. A loop, not a pattern: it runs for every row and cell.
 */
function wholeNumber(text: string, from = 0): number {
  const length = text.length - from;
  if (length < 1 || length > 7 || text.charCodeAt(from) === ZERO) return -1;
  let n = 0;
  for (let i = from; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code < ZERO || code > NINE) return -1;
    n = n * 10 + (code - ZERO);
  }
  return n;
}

/** A cell reference as Excel writes it: up to three capitals and a row, each with an optional `$`. */
function cellOf(text: string | undefined): Cell | undefined {
  if (text === undefined) return undefined;
  let i = text.charCodeAt(0) === DOLLAR ? 1 : 0;
  const letters = i;
  let col = 0;
  for (
    let code = text.charCodeAt(i);
    code >= LETTER_A && code <= LETTER_Z;
    code = text.charCodeAt(++i)
  )
    col = col * 26 + (code - LETTER_A + 1);
  if (i === letters || i - letters > 3) return undefined;
  if (text.charCodeAt(i) === DOLLAR) i++;
  const row = wholeNumber(text, i);
  return row >= 1 && row <= MAX_ROW && col <= MAX_COL ? { row, col } : undefined;
}

function columnOf(text: string): number | undefined {
  const match = COLUMN.exec(text);
  const col = match ? lettersToCol(match[1]) : 0;
  return col >= 1 && col <= MAX_COL ? col : undefined;
}

function rowOf(text: string): number | undefined {
  const match = ROW.exec(text);
  const row = match ? Number(match[1]) : 0;
  return row >= 1 && row <= MAX_ROW ? row : undefined;
}

/** A cell, a rectangle, or (when `whole` is allowed) entire rows or columns, spelled as Excel spells them. */
function areaOf(text: string, allowWhole: boolean): Area {
  const parts = text.split(':');
  if (parts.length === 1) {
    const cell = cellOf(parts[0]);
    if (!cell) throw unreadable();
    return { top: cell.row, left: cell.col, bottom: cell.row, right: cell.col, whole: false };
  }
  if (parts.length !== 2) throw unreadable();
  const [from, to] = parts;
  const first = cellOf(from);
  const last = cellOf(to);
  if (first && last)
    return {
      top: Math.min(first.row, last.row),
      left: Math.min(first.col, last.col),
      bottom: Math.max(first.row, last.row),
      right: Math.max(first.col, last.col),
      whole: false,
    };
  if (allowWhole) {
    const columns = [columnOf(from), columnOf(to)];
    const rows = [rowOf(from), rowOf(to)];
    if (columns.every(Boolean) || rows.every(Boolean))
      return { top: 0, left: 0, bottom: 0, right: 0, whole: true };
  }
  throw unreadable();
}

function cellsIn(area: Area): number {
  return area.whole ? 0 : (area.bottom - area.top + 1) * (area.right - area.left + 1);
}

/** How many times `for (i = from; i <= to; i++)` runs, as ExcelJS's loops would. */
function iterations(from: number | undefined, to: number | undefined): number {
  if (from === undefined || to === undefined) return 0;
  // comparisons with NaN are false, so such a loop never runs; one with an infinite bound never ends
  return to >= from ? to - from + 1 : 0;
}

/** The cells ExcelJS creates for a defined name whose text is `text`, read with ExcelJS's own code. */
export function definedNameCells(text: string): number {
  const xform = new DefinedNameXform();
  xform.parseOpen({ name: 'definedName', attributes: {} });
  xform.parseText(text);
  xform.parseClose('definedName');
  let cells = 0;
  for (const range of xform.model.ranges) {
    if (!EXPANDED_NAME_RANGE.test(range.split('!').pop() ?? '')) continue;
    const location = colCache.decodeEx(range);
    cells += location.top
      ? iterations(location.top, location.bottom) * iterations(location.left, location.right)
      : 1;
  }
  return cells;
}

/** What the workbook declares so far, all parts together. */
class Totals {
  sheets = 0;
  cells = 0;
  rows = 0;
  columns = 0;
  mergedRanges = 0;

  constructor(readonly limits: Limits) {}

  add(code: 'sheets' | 'cells' | 'rows' | 'columns' | 'mergedRanges', n: number): void {
    this[code] += n;
    checkLimit(this.limits, code, this[code]);
  }

  /** One written cell: the common case, kept cheap. */
  addCell(): void {
    const limit = this.limits.cells;
    // a missing or non-numeric limit goes to the full check, which refuses it
    if (typeof limit !== 'number' || !(++this.cells <= limit))
      checkLimit(this.limits, 'cells', this.cells);
  }
}

/** One worksheet part: its cells, merged ranges, validations and inline strings, and how far it reaches. */
class WorksheetCount implements XmlHandler {
  readonly names = new Set(['row', 'c', 'col', 'mergeCell', 'dataValidation', 'is']);
  private lastRow = 0;
  private lastColumn = 0;

  constructor(private readonly totals: Totals) {}

  private reach(row: number, col: number): void {
    if (row > this.lastRow) this.lastRow = row;
    if (col > this.lastColumn) this.lastColumn = col;
  }

  open(local: string, attributes: XmlAttributes): 'count' | undefined {
    switch (local) {
      case 'row': {
        const row = wholeNumber(attributes.raw('r') ?? '');
        if (row < 1 || row > MAX_ROW) throw unreadable();
        if (row > this.lastRow) this.lastRow = row;
        return undefined;
      }
      case 'c': {
        const cell = cellOf(attributes.raw('r'));
        if (!cell) throw unreadable();
        this.reach(cell.row, cell.col);
        this.totals.addCell();
        return undefined;
      }
      case 'col': {
        const min = wholeNumber(attributes.raw('min') ?? '');
        const max = wholeNumber(attributes.raw('max') ?? '');
        if (min < 1 || max < min || max > MAX_COL) throw unreadable();
        this.reach(0, max);
        return undefined;
      }
      case 'mergeCell': {
        const area = areaOf(attributes.raw('ref') ?? '', false);
        this.reach(area.bottom, area.right);
        this.totals.add('mergedRanges', 1);
        this.totals.add('cells', cellsIn(area));
        return undefined;
      }
      case 'dataValidation': {
        // a validation of Excel 2010 and later keeps its range in an element, which ExcelJS does not read
        const sqref = attributes.raw('sqref');
        if (sqref === undefined) return undefined;
        for (const range of sqref.split(' '))
          this.totals.add('cells', cellsIn(areaOf(range, true)));
        return undefined;
      }
      case 'is':
        return 'count';
      default:
        return undefined;
    }
  }

  close(local: string, length: number | string | undefined): void {
    if (local === 'is') checkLimit(this.totals.limits, 'stringLength', length as number);
  }

  /** The sheet is read: its reach counts towards the rows and columns. */
  finish(): void {
    this.totals.add('rows', this.lastRow);
    this.totals.add('columns', this.lastColumn);
  }
}

/** The workbook part: its sheets, and the cells its defined names cover. */
function workbookCount(totals: Totals): XmlHandler {
  return {
    names: new Set(['sheet', 'definedName']),
    open(local) {
      if (local === 'sheet') totals.add('sheets', 1);
      return local === 'definedName' ? 'collect-plain' : undefined;
    },
    close(local, text) {
      if (local === 'definedName') totals.add('cells', definedNameCells(text as string));
    },
  };
}

/** Every shared string's length. */
function sharedStringsCount(limits: Limits): XmlHandler {
  return {
    names: new Set(['si']),
    open: () => 'count',
    close: (_, length) => checkLimit(limits, 'stringLength', length as number),
  };
}

/** Every number format's length. */
function stylesCount(limits: Limits): XmlHandler {
  return {
    names: new Set(['numFmt']),
    open(_, attributes) {
      checkLimit(limits, 'formatLength', attributes.text('formatCode')?.length ?? 0);
      return undefined;
    },
  };
}

/** The scan profile that enforces the workbook limits. */
export function workbookSizeCheck(limits: Limits): ScanProfile {
  const totals = new Totals(limits);
  let sheet: WorksheetCount | undefined;
  return {
    handlerFor(name) {
      if (name === WORKBOOK_PART) return workbookCount(totals);
      if (name === SHARED_STRINGS_PART) return sharedStringsCount(limits);
      if (name === STYLES_PART) return stylesCount(limits);
      if (!WORKSHEET_PART.test(name)) return undefined;
      sheet = new WorksheetCount(totals);
      return sheet;
    },
    scanned() {
      sheet?.finish();
      sheet = undefined;
    },
  };
}
