/**
 * Recompute cached values of formula cells with HyperFormula.
 *
 * Recalculating costs in proportion to the cells the formulas reference and
 * the arrays they make, which the limits on a file do not bound. So before
 * building anything the work HyperFormula would do is counted (`recalcWork`)
 * with its own parser, which reads references the way it will evaluate them
 * (a reversed range, A1 : B9, OFFSET with fixed arguments), and beyond the
 * formula budget (formula.ts) the model is returned as it was, with a notice.
 * Text costs apart from references: HyperFormula reads every text a cell
 * holds, and a formula can double the text of the cell it reads. The text the
 * cells hold is counted with the work, and the text formulas make is counted
 * while HyperFormula makes it: past what a cell holds it is #VALUE!, as in
 * Excel, and past TEXT_BUDGET with the text held the recalculation stops,
 * again leaving the model as it was with a notice.
 *
 * LICENSE NOTE: HyperFormula is dual-licensed GPLv3 / commercial. This project
 * uses the GPLv3 key. A commercial product must buy a licence or swap this
 * module for another engine (the rest of the engine does not depend on it).
 */
import { collectGarbage } from '../common/collect-garbage';
import {
  CellError,
  DenseSparseChooseBasedOnThreshold,
  DetailedCellError,
  ErrorType,
  FunctionPlugin,
  HyperFormula,
  type ConfigParams,
  type RawCellContent,
  type SimpleCellAddress,
  type SimpleCellRange,
} from 'hyperformula';
import { EXCEL_ERRORS } from '../common/excel-errors';
import { must } from '../common/must';
import { MAX_COL, MAX_ROW, parseA1, parseRange, quoteSheetName, toA1 } from './a1';
import { heldAsStored } from './held';
import { excelTextNumber } from './text-numbers';
import {
  FORMULA_WORK_BUDGET,
  referenceRects,
  REFERENCES_PER_UNIT,
  WorkTally,
  type Box,
  type FormulaWork,
  skipBrackets,
} from './formula';
import {
  FormulaReader,
  isVolatile,
  exactTableArea,
  reach,
  readsAs,
  stretchedArea,
  type Area,
  type DependencyGraph,
  type Reading,
} from './reads';
import {
  cellKey,
  positionKey,
  isEmptyCell,
  type CellModel,
  type CellValue,
  type Pos,
  type SheetModel,
  type TableRange,
  withSheets,
  type Workbook,
  type WorkbookModel,
  cellList,
  listingCells,
} from './types';
import { dateToSerial, formatValue, isError } from './values';
import { asExcelText, excelDigits, installExcelRounding } from './excel-rounding';
import { textConverters } from './text-readers';
import { GRAPH_COMPLETE } from './graph-trust';
import { engineHolding, releaseEngine } from './kept-engine';
import { displayFormula } from './stored-form';
import { skippingNestedSubtotals } from './nested-subtotals';
import {
  argumentsOf,
  literalEnd,
  UNSURE_FUNCTIONS,
  type ComputedValue,
  unsureOnInputs,
} from './unsure-inputs';
import { expandingThreeD } from './three-d';

/**
 * Below this share of filled cells a sheet is held sparsely. HyperFormula's
 * default holds every sheet densely, an array as wide as the sheet for every
 * row, so one value in the last cell of a sheet would cost billions of slots;
 * at a quarter full, the dense form costs at most four slots per cell.
 */
const DENSE_FILL = 0.25;

/** The longest text a cell holds in Excel; a formula making longer text shows #VALUE! there. */
const MAX_TEXT = 32_767;

/** How many formulas are counted between clearing the parser's cache, which keeps every formula it has read. */
const PARSE_CACHE_FORMULAS = 20_000;

/** Said by every result whose formula values were not recalculated because of the budget. */
export const RECALC_SKIPPED =
  'The workbook’s formulas reference more cells than the engine recalculates, so their results were not recalculated.';

/**
 * The most characters of text one recalculation reads and makes: the text
 * every cell holds (a text held by many cells counts for each, as each is
 * read), and the text the functions and `&` of the formulas make (or pass
 * on, as a lookup does: an upper bound). That is about 130 characters a cell
 * for a sheet at the cell limit. Measured: 96 million characters held cost
 * 58 MB and 0.4 s; 99 million made cost 117 MB and 0.2 s.
 */
const TEXT_BUDGET = 100_000_000;

/** Said by every result whose formula values were not recalculated because of TEXT_BUDGET. */
export const RECALC_TOO_MUCH_TEXT =
  'The workbook and its formulas hold more text than the engine recalculates, so the formulas’ results were not recalculated.';

/** Said when the calculation engine stopped with an error, so nothing was recalculated. */
export const RECALC_FAILED =
  'The engine could not recalculate the workbook’s formulas, so their results were not recalculated.';

export interface RecalcResult {
  model: Workbook;
  /** Number of formula cells whose value changed. */
  changed: number;
  /** formula cells a change may feed that the engine cannot compute: they keep Excel's value and are marked `stale` */
  stale?: Pos[];
  /**
   * formula cells among the changed ones whose value is several values,
   * spilling into the cells beside: what a formula stored without Excel's
   * dynamic-array data cannot hold (a typed one is refused)
   */
  spilled?: Pos[];
  /**
   * RECALC_SKIPPED, RECALC_TOO_MUCH_TEXT or RECALC_FAILED when nothing was
   * recalculated: `model` is then the model given, but with `changed` every
   * formula a change reaches keeps Excel's value marked, and is in `stale`
   */
  notice?: string;
}

const MONTH = '(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\\.?';
/**
 * Text Excel would read as a date by the computer's settings: day and month
 * in numbers (10/03/2024, 3/10, 10.03.24, 10-03), or a month's name (3 Oct 2024,
 * Oct 3, 2024, 3-Oct). Not the ISO form, which every locale reads alike.
 */
const LOCALE_DATE = new RegExp(
  `^\\s*(?:\\d{1,2}(?:[/\\-]\\d{1,2}(?:[/.\\-]\\d{1,4})?|\\.\\d{1,2}\\.\\d{1,4})|\\d{1,2}[\\s\\-/]*${MONTH}(?:[\\s\\-/,]+\\d{1,4})?|${MONTH}[\\s\\-/]+\\d{1,2}(?:[\\s,\\-/]+\\d{1,4})?)(?:\\s+\\d{1,2}:\\d{2}(?::\\d{2})?(?:\\s*[ap]m)?)?\\s*$`,
  'i',
);
/** A string literal in a formula ("" is a quote inside it). */
const STRING_LITERAL = /"((?:[^"]|"")*)"/g;

/**
 * The cells holding text a locale would read as a date: text constants, and
 * formulas with such a string literal (DATEVALUE("10/03/2024")).
 */
export function localeDateText(model: WorkbookModel): Pos[] {
  const found: Pos[] = [];
  for (const sheet of model.sheets)
    for (const cell of cellList(sheet)) {
      const holds = cell.formula
        ? cell.formula.includes('"') &&
          [...cell.formula.matchAll(STRING_LITERAL)].some((match) =>
            LOCALE_DATE.test(match[1].replaceAll('""', '"')),
          )
        : typeof cell.value === 'string' && LOCALE_DATE.test(cell.value);
      if (holds) found.push({ sheet: sheet.name, r: cell.r, c: cell.c });
    }
  return found;
}

/** Text in the one date form every locale reads alike, which Excel and HyperFormula both read as that day. */
const ISO_DATE = /^ *\d{4}-\d{1,2}-\d{1,2} *$/;

/**
 * The text cells that arithmetic on them (A1*1, A1+0, --A1, VALUE(A1)) may
 * read otherwise than Excel: those whose reading as a number by Excel's
 * rules (text-numbers.ts) is not known, or is not HyperFormula's (a number
 * beside a no-break space is #VALUE! to Excel and the number to
 * HyperFormula; a thousands comma the other way round). HyperFormula's
 * reading is its own, found by giving it the texts. A text Excel reads as
 * #VALUE! by these rules is given only when it holds more than plain ASCII:
 * HyperFormula reads no plain text as a number Excel does not.
 */
export function unsureNumberText(model: WorkbookModel): Pos[] {
  const texts = new Map<string, Pos[]>();
  for (const sheet of model.sheets)
    for (const cell of cellList(sheet)) {
      const text = cell.value;
      if (cell.formula || typeof text !== 'string' || !/\p{Nd}/u.test(text) || ISO_DATE.test(text))
        continue;
      if (excelTextNumber(text) === null && !/[^\u0020-\u007E]/.test(text)) continue;
      const at = texts.get(text);
      const pos = { sheet: sheet.name, r: cell.r, c: cell.c };
      if (at) at.push(pos);
      else texts.set(text, [pos]);
    }
  if (!texts.size) return [];
  const distinct = [...texts.keys()];
  const probe = engineHolding(`probe ${!!model.date1904}`, config(!!model.date1904), {
    sheets: [['Probe', distinct.map((text, i) => ["'" + text, `=A${i + 1}*1`])]],
    namesKey: '',
    addNames: () => undefined,
  });
  let healthy = false;
  try {
    const sheet = must(probe.getSheetId(probe.getSheetNames()[0]), 'the probe sheet');
    const found: Pos[] = [];
    for (const [i, text] of distinct.entries()) {
      const theirs = probe.getCellValue({ sheet, row: i, col: 1 });
      const excel = excelTextNumber(text);
      const alike =
        excel !== undefined &&
        (typeof theirs === 'number'
          ? excel !== null && Math.abs(theirs - excel) <= 1e-12 * Math.max(1, Math.abs(excel))
          : excel === null);
      if (!alike) for (const item of texts.get(text) ?? []) found.push(item);
    }
    healthy = true;
    return found;
  } finally {
    releaseEngine(probe, healthy);
  }
}

/** HyperFormula's settings for a workbook in the 1904 date system or not: always said, never assumed. */
export const config = (date1904: boolean): Partial<ConfigParams> => {
  installExcelRounding();
  return {
    licenseKey: 'gpl-v3',
    // serial numbers count from the workbook's own day 0, so date functions agree with its dates
    // and the 1900 system's day 60 is 29 February 1900, as in Excel (DATE(1900,1,1) is 1)
    ...(date1904
      ? { nullDate: { year: 1904, month: 1, day: 1 } }
      : { nullDate: { year: 1899, month: 12, day: 31 }, leapYear1900: true }),
    useColumnIndex: false,
    // text is read as a date only in the one form every locale reads alike (2024-03-10): Excel
    // reads 10/03/2024 by the computer's settings, which the file does not record, and
    // HyperFormula's default guesses day first. A formula reading other date-like text is marked
    // (localeDateText)
    dateFormats: ['YYYY-MM-DD'],
    // comparisons and sums as Excel makes them (10.1+20.2=30.3 is TRUE, 0.1+0.2-0.3 is 0), and
    // values to the 15 significant digits Excel keeps (14 places past the first digit)
    smartRounding: true,
    precisionRounding: 14,
    // two numbers are equal when they agree to 15 significant digits, as in Excel
    // (1.11111111111111=1.1111111111111 is FALSE): HyperFormula's default is 1e-13
    precisionEpsilon: 1e-15,
    // text compares whatever its case but not whatever its accents, as in Excel ("Jose"="José" is
    // FALSE, and COUNTIF finds no José for Jose): HyperFormula's default ignores accents (the
    // twenty-second review, should 2); sorted lookups and text criteria use the same order
    // (text-order.ts)
    accentSensitive: true,
    caseSensitive: false,
    // a formula that refers to an empty cell is 0, as in Excel (=D7 counts in AVERAGE and COUNT)
    evaluateNullToZero: true,
    // HyperFormula's own defaults stop at 40,000 rows; a sheet may be as large as Excel allows
    maxRows: MAX_ROW,
    maxColumns: MAX_COL,
    chooseAddressMappingPolicy: new DenseSparseChooseBasedOnThreshold(DENSE_FILL),
  };
};

/** A model value as HyperFormula reads it: dates as serial numbers. */
function calcValue(value: CellValue, date1904: boolean): number | string | boolean | null {
  if (value === null) return null;
  if (typeof value === 'object') {
    if ('date' in value) return dateToSerial(new Date(value.date), date1904);
    // an error typed into a cell is that error to what reads it, not a blank
    return isError(value) ? value.error : null;
  }
  return value;
}

/** Aggregates whose arguments Excel takes as references: a CHOOSE in one may return a range. */
const AGGREGATES = new Set([
  'SUM',
  'SUMPRODUCT',
  'AVERAGE',
  'MIN',
  'MAX',
  'COUNT',
  'COUNTA',
  'PRODUCT',
]);
/** A number, or one cell (on another sheet too): the index of a CHOOSE no array can change. */
const ONE_VALUE = /^\s*(?:\d+(?:\.\d+)?|(?:(?:'(?:[^']|'')+'|[\w.]+)!)?\$?[A-Z]{1,3}\$?\d+)\s*$/i;
const WORD = /[A-Za-z_\\][\w.]*/y;

/** A range written out (on another sheet too), which INDEX(…,0,n) can be read through. */
const WRITTEN_RANGE =
  /^\s*((?:'(?:[^']|'')+'|[\w.]+)!)?(\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)\s*$/i;

/**
 * INDEX(range,0,n) and INDEX(range,n,0), a whole column or row of a range
 * written out, with n a number: that column or row, written out, as
 * HyperFormula refuses a 0 there; #REF! past the range's edge, as Excel
 * gives. undefined for any other INDEX (n computed, a name), which stays
 * refused, so its formula keeps Excel's value, marked.
 */
/**
 * INDEX's arguments with each row or column left out, or 0, given as Excel
 * reads it (forHyperFormula): 1 over a range one row (column) high (wide),
 * else 0 where left out. Undefined when none changes.
 */
function indexWithLinesGiven(texts: string[]): string[] | undefined {
  if (texts.length < 2 || texts.length > 3) return undefined;
  const written = WRITTEN_RANGE.exec(texts[0]) ?? WRITTEN_CELL.exec(texts[0]);
  const area = written ? parseRange(written[2].replaceAll('$', '')) : undefined;
  let changed = false;
  const out = texts.map((text, k) => {
    const trimmed = text.trim();
    if (k === 0 || (trimmed !== '' && trimmed !== '0')) return text;
    const single = area && (k === 1 ? area.r1 === area.r2 : area.c1 === area.c2);
    if (single) {
      changed = true;
      return '1';
    }
    if (trimmed !== '') return text;
    changed = true;
    return '0';
  });
  return changed ? out : undefined;
}

function wholeLine(texts: string[]): string | undefined {
  const written = texts.length === 3 ? WRITTEN_RANGE.exec(texts[0]) : null;
  if (!written) return undefined;
  const [row, column] = [texts[1].trim(), texts[2].trim()];
  const whole = row === '0' ? column : column === '0' ? row : undefined;
  if (whole === undefined || !/^\d+$/.test(whole) || whole === '0') return undefined;
  const { r1, c1, r2, c2 } = parseRange(written[2].replaceAll('$', ''));
  const n = Number(whole);
  const prefix = written[1] ?? '';
  if (row === '0')
    return c1 + n - 1 > c2 ? '#REF!' : `${prefix}${toA1(r1, c1 + n - 1)}:${toA1(r2, c1 + n - 1)}`;
  return r1 + n - 1 > r2 ? '#REF!' : `${prefix}${toA1(r1 + n - 1, c1)}:${toA1(r1 + n - 1, c2)}`;
}

// ---------------------------------------------------------------------------
// Names HyperFormula cannot read (the ninth review, item 11)
// ---------------------------------------------------------------------------

/**
 * The letters HyperFormula reads in a name and in a sheet's name written
 * without quotes: Latin ones only (its parser-consts.ts). A defined name in
 * Cyrillic or Chinese (Ставка, 売上), which Excel allows, it refuses, and
 * every formula using one stayed uncomputed and marked; so did a formula
 * naming such a sheet without quotes (Лист1!A1), as Excel writes it.
 */
const HF_NAME = /^[A-Za-z\u00C0-\u02AF_][A-Za-z\u00C0-\u02AF0-9_.]*$/;
const HF_SHEET = /^[A-Za-z\u00C0-\u02AF0-9_]+$/;
/** A name, a sheet's name or a function's as Excel allows it (reads.ts IDENTIFIER). */
const EXCEL_WORD = /[\p{L}_\\][\p{L}\p{N}_.?\\]*/uy;
const WORD_START = /[\p{L}_\\]/u;
const WORD_PART = /[\p{L}\p{N}_.?\\$]/u;

/** The defined names HyperFormula refuses (lower-cased), each to an alias it reads that the workbook does not use. */
function nameAliases(model: WorkbookModel): Map<string, string> {
  const out = new Map<string, string>();
  const taken = new Set((model.names ?? []).map((name) => name.name.toLowerCase()));
  let next = 0;
  for (const { name } of model.names ?? []) {
    const key = name.toLowerCase();
    if (name.startsWith('_xlnm.') || HF_NAME.test(name) || out.has(key)) continue;
    let alias: string;
    do alias = `_xcs_${++next}`;
    while (taken.has(alias));
    out.set(key, alias);
  }
  return out;
}

/**
 * The formula as HyperFormula can read it: each defined name in `aliases` by
 * its alias, and a sheet's name it cannot read bare put in quotes. Text in
 * quotes, functions and tables are left alone.
 */
export function withReadableNames(formula: string, aliases: ReadonlyMap<string, string>): string {
  let out = '';
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      const end = literalEnd(formula, i);
      out += formula.slice(i, end + 1);
      i = end;
      continue;
    }
    if (!WORD_START.test(ch) || WORD_PART.test(formula[i - 1] ?? '')) {
      out += ch;
      continue;
    }
    EXCEL_WORD.lastIndex = i;
    const word = EXCEL_WORD.exec(formula)?.[0] ?? ch;
    const next = formula[i + word.length] ?? '';
    if (next === '!') out += HF_SHEET.test(word) ? word : `'${word}'`;
    else if (next === '(' || next === '[') out += word;
    else out += aliases.get(word.toLowerCase()) ?? word;
    i += word.length - 1;
  }
  return out;
}

/** A defined name's formula naming one cell of a sheet, absolutely: Voyage!$C$16, 'My sheet'!$A$1. */
const NAMED_CELL = /^\s*((?:'(?:[^']|'')+'|[^\s!'"(),:;]+)!\$[A-Z]{1,3}\$\d+)\s*$/i;

/**
 * The cell each defined name naming one cell refers to, by the name
 * (lower-cased) and its scope (a sheet's name lower-cased, '' for the
 * workbook): null where a name in that scope names something else, so it
 * hides the workbook's of the same name on its sheet.
 */
type CellNames = Map<string, Map<string, string | null>>;

function cellNames(model: WorkbookModel): CellNames {
  const out: CellNames = new Map();
  for (const name of model.names ?? []) {
    if (name.name.startsWith('_xlnm.')) continue;
    const scopes = out.get(name.name.toLowerCase()) ?? new Map<string, string | null>();
    scopes.set(name.scope?.toLowerCase() ?? '', NAMED_CELL.exec(name.formula)?.[1] ?? null);
    out.set(name.name.toLowerCase(), scopes);
  }
  for (const [key, scopes] of out)
    if (![...scopes.values()].some((cell) => cell !== null)) out.delete(key);
  return out;
}

/**
 * The formula on sheet `own` with each defined name that names one cell
 * written as that cell (realcheck r17, F10). Excel reads such a name as the
 * reference it is: ISBLANK of a name of an empty cell is TRUE, COUNT of it 0,
 * and SUM of a name of a cell holding TRUE or "3" skips it. HyperFormula
 * computes a name to a value first, an empty cell's as 0, so
 * IF(ISBLANK(name),"",name) gave 0 where Excel gives "". A name after a
 * sheet's name (Sheet1!Name), before a bracket, and text in quotes are left.
 */
export function withCellNamesWritten(formula: string, own: string, names: CellNames): string {
  if (!names.size) return formula;
  const sheet = own.toLowerCase();
  let out = '';
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      const end = literalEnd(formula, i);
      out += formula.slice(i, end + 1);
      i = end;
      continue;
    }
    if (!WORD_START.test(ch) || WORD_PART.test(formula[i - 1] ?? '')) {
      out += ch;
      continue;
    }
    EXCEL_WORD.lastIndex = i;
    const word = EXCEL_WORD.exec(formula)?.[0] ?? ch;
    const next = formula[i + word.length] ?? '';
    const scopes = names.get(word.toLowerCase());
    const cell =
      scopes && formula[i - 1] !== '!' && next !== '!' && next !== '(' && next !== '['
        ? scopes.has(sheet)
          ? scopes.get(sheet)
          : scopes.get('')
        : undefined;
    out += cell ?? word;
    i += word.length - 1;
  }
  return out;
}

/** A cell's absolute A1 address: $C$5. */
const absolute = (r: number, c: number): string =>
  toA1(r, c).replace(/^([A-Z]+)(\d+)$/, (_, col: string, row: string) => `$${col}$${row}`);

/** A name as Excel writes one before a table's brackets. */
const TABLE_NAME = /[\p{L}_\\][\p{L}\p{N}_.\\]*/uy;

/**
 * A formula with each of its tables' structured references (Sales[Amt],
 * Sales[[#This Row],[Qty]], Sales[#Totals]) written as the cells it reads
 * from the cell `at` ('Data'!$B$2:$B$40), which HyperFormula reads; one
 * that is not one rectangle exactly (`exactTableArea`) is left, and the
 * formula is not computed. Text in quotes and an external workbook's
 * brackets are left as they are.
 */
export function withTablesWritten(
  formula: string,
  tables: ReadonlyMap<string, TableRange>,
  at: { r: number; c: number },
): string {
  if (!tables.size || !formula.includes('[')) return formula;
  let out = '';
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      // a text, or a quoted sheet's name: to its closing quote, a doubled one inside it
      let end = i + 1;
      while (end < formula.length && !(formula[end] === ch && formula[end + 1] !== ch))
        end += formula[end] === ch ? 2 : 1;
      out += formula.slice(i, end + 1);
      i = end + 1;
      continue;
    }
    if (ch === '[') {
      const end = skipBrackets(formula, i);
      out += formula.slice(i, end);
      i = end;
      continue;
    }
    TABLE_NAME.lastIndex = i;
    const word =
      /[\p{L}_\\]/u.test(ch) && !/[\p{L}\p{N}_.]/u.test(formula[i - 1] ?? '')
        ? TABLE_NAME.exec(formula)?.[0]
        : undefined;
    if (!word) {
      out += ch;
      i++;
      continue;
    }
    const next = i + word.length;
    const table = formula[next] === '[' ? tables.get(word.toLowerCase()) : undefined;
    if (!table) {
      out += word;
      i = next;
      continue;
    }
    const end = skipBrackets(formula, next);
    const area = exactTableArea(table, formula.slice(next, end), at);
    out += area
      ? `${quoteSheetName(table.sheet)}!${absolute(area.r1, area.c1)}${
          area.r1 === area.r2 && area.c1 === area.c2 ? '' : `:${absolute(area.r2, area.c2)}`
        }`
      : formula.slice(i, end);
    i = end;
  }
  return out;
}

/**
 * The model as HyperFormula is given it (`withReadableNames`): the same
 * model when every name and sheet's name is one it reads and it has no
 * table, else a copy whose formulas and names read so, each table's
 * structured references written as cells (`withTablesWritten`). Positions
 * and values are unchanged.
 */
function readableByHyperFormula(model: WorkbookModel): WorkbookModel {
  const aliases = nameAliases(model);
  const tables = new Map((model.tables ?? []).map((table) => [table.name.toLowerCase(), table]));
  const namedCells = cellNames(model);
  if (
    !aliases.size &&
    !tables.size &&
    !namedCells.size &&
    model.sheets.every((sheet) => HF_SHEET.test(sheet.name))
  )
    return model;
  const sheets = model.sheets.map((sheet) => {
    let cells: SheetModel['cells'] | undefined;
    for (const key in sheet.cells) {
      const cell = sheet.cells[key];
      if (!cell.formula) continue;
      const formula = withReadableNames(
        withTablesWritten(withCellNamesWritten(cell.formula, sheet.name, namedCells), tables, cell),
        aliases,
      );
      if (formula === cell.formula) continue;
      cells ??= { ...sheet.cells };
      cells[key] = { ...cell, formula };
    }
    return cells ? { ...sheet, cells } : sheet;
  });
  const names = model.names?.map((name) => ({
    ...name,
    name: aliases.get(name.name.toLowerCase()) ?? name.name,
    formula: withReadableNames(name.formula, aliases),
  }));
  return { ...model, sheets, names };
}

/** One cell written out (on another sheet too). */
const WRITTEN_CELL = /^\s*((?:'(?:[^']|'')+'|[\w.]+)!)?(\$?[A-Z]{1,3}\$?\d+)\s*$/i;

/** A range or a cell written out, as an area (its sheet left out), and its sheet's prefix. */
function writtenArea(text: string): { area: Area; prefix: string } | undefined {
  const range = WRITTEN_RANGE.exec(text);
  const cell = range ? null : WRITTEN_CELL.exec(text);
  const match = range ?? cell;
  if (!match) return undefined;
  const at = match[2].replaceAll('$', '');
  const { r1, c1, r2, c2 } = range ? parseRange(at) : { ...parseA1(at), ...pair(parseA1(at)) };
  return {
    area: {
      sheet: '',
      r1: Math.min(r1, r2),
      c1: Math.min(c1, c2),
      r2: Math.max(r1, r2),
      c2: Math.max(c1, c2),
    },
    prefix: match[1] ?? '',
  };
}

const pair = (cell: { r: number; c: number }) => ({
  r1: cell.r,
  c1: cell.c,
  r2: cell.r,
  c2: cell.c,
});

/** For a function that stretches a range: the argument stretched, and the one whose shape it takes (reads.ts). */
const STRETCHED_ARGUMENT: Record<string, { stretched: number; shape: number }> = {
  SUMIF: { stretched: 2, shape: 0 },
  AVERAGEIF: { stretched: 2, shape: 0 },
  LOOKUP: { stretched: 2, shape: 1 },
};

/**
 * The formula with each range a function stretches written out stretched
 * (SUMIF(A1:A3,">0",B1) as SUMIF(A1:A3,">0",B1:B3)): HyperFormula refuses
 * ranges of unequal size (#VALUE!), where Excel reads the range as far as the
 * other's shape. A range not written out (a name, INDEX(…)) is left as it is:
 * HyperFormula's #VALUE! then keeps Excel's value, marked.
 */
function withStretchedRanges(formula: string): string {
  const calls: Array<{ name: string; open: number }> = [];
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      i = literalEnd(formula, i);
      continue;
    }
    WORD.lastIndex = i;
    const match =
      /[A-Za-z_\\]/.test(ch) && !/[\w.$]/.test(formula[i - 1] ?? '') && WORD.exec(formula);
    if (!match) continue;
    const name = match[0].toUpperCase().replace(/^_XLFN\./, '');
    i += match[0].length - 1;
    if (STRETCHED_ARGUMENT[name] && formula[i + 1] === '(') calls.push({ name, open: i + 1 });
  }
  let out = formula;
  // from the last, so each call's place in the text is still where it was found
  for (const { name, open } of calls.toReversed()) {
    const { texts } = argumentsOf(out, open);
    const { stretched, shape } = STRETCHED_ARGUMENT[name];
    if (texts.length <= stretched) continue;
    const written = writtenArea(texts[stretched]);
    const by = writtenArea(texts[shape]);
    if (!written || !by) continue;
    const area = stretchedArea(name, written.area, by.area);
    if (
      area.r1 === written.area.r1 &&
      area.r2 === written.area.r2 &&
      area.c1 === written.area.c1 &&
      area.c2 === written.area.c2
    )
      continue;
    const from = open + 1 + texts.slice(0, stretched).reduce((n, text) => n + text.length + 1, 0);
    const to = from + texts[stretched].length;
    out = `${out.slice(0, from)}${written.prefix}${toA1(area.r1, area.c1)}:${toA1(area.r2, area.c2)}${out.slice(to)}`;
  }
  return out;
}

/** How far a workbook's data reaches: its longest sheet's rows, its widest sheet's columns. */
export interface Extent {
  rows: number;
  cols: number;
}

export function extentOf(model: WorkbookModel): Extent {
  let rows = 1;
  let cols = 1;
  for (const sheet of model.sheets) {
    rows = Math.max(rows, sheet.rowCount);
    cols = Math.max(cols, sheet.colCount);
  }
  return { rows, cols };
}

/**
 * Functions whose value over a range does not change when empty cells are
 * added to or taken from the range's end: they skip empty cells (or count
 * them as nothing added). Not COUNTBLANK, ROWS, INDEX, MATCH or a lookup,
 * whose value hangs on where or how many the cells are (excel-functions.ts),
 * nor AVERAGEIFS, which HyperFormula may average an empty cell into.
 */
const EMPTY_BLIND = new Set(
  (
    'SUM SUMIFS SUMSQ SUMPRODUCT PRODUCT COUNT COUNTA AVERAGE AVERAGEA MAX MIN MAXA MINA ' +
    'MEDIAN LARGE SMALL MODE MODE.SNGL PERCENTILE PERCENTILE.INC QUARTILE QUARTILE.INC ' +
    'STDEV STDEV.S STDEV.P STDEVA STDEVP STDEVPA VAR VAR.S VAR.P VARA VARP VARPA GEOMEAN HARMEAN ' +
    'AND OR XOR'
  ).split(' '),
);

const heightOf = (rect: { r1: number; r2: number }) => rect.r2 - rect.r1 + 1;
const widthOf = (rect: { c1: number; c2: number }) => rect.c2 - rect.c1 + 1;

/**
 * The formula with each range written out past the workbook's data cut at
 * its end (SUM(B1:B1048576) as SUM(B1:B2100)), as a whole column already is:
 * HyperFormula makes a cell for every position of a range written out, 345 MB
 * for one range to the bottom of a sheet, so one such formula stopped the
 * whole workbook's recalculation (the ninth review). Cut only where the value
 * cannot change: every range past the data is a whole argument of a function
 * that skips empty cells (EMPTY_BLIND), and the ranges cut keep the shapes
 * they had beside one another (all cut along rows span the same rows, and no
 * range left as it is had their height; the same along columns).
 */
export function withRangesCut(formula: string, extent: Extent): string {
  if (!/\d\s*:\s*'?[\w.$]/.test(formula)) return formula;
  const rects = referenceRects(formula, '').filter((rect) => !rect.whole);
  const pastRows = rects.filter((rect) => rect.r2 > extent.rows);
  const pastCols = rects.filter((rect) => rect.c2 > extent.cols);
  if (!pastRows.length && !pastCols.length) return formula;
  const sameSpan = (list: typeof rects, of: (rect: (typeof rects)[number]) => string) =>
    list.every((rect) => of(rect) === of(list[0]));
  if (!sameSpan(pastRows, (rect) => `${rect.r1}:${rect.r2}`)) return formula;
  if (!sameSpan(pastCols, (rect) => `${rect.c1}:${rect.c2}`)) return formula;
  if (
    pastRows.length &&
    rects.some((rect) => !pastRows.includes(rect) && heightOf(rect) === heightOf(pastRows[0]))
  )
    return formula;
  if (
    pastCols.length &&
    rects.some((rect) => !pastCols.includes(rect) && widthOf(rect) === widthOf(pastCols[0]))
  )
    return formula;
  // the ranges past the data that are a whole argument of a function skipping empty cells
  const cuts: Array<{ from: number; to: number; text: string }> = [];
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      i = literalEnd(formula, i);
      continue;
    }
    WORD.lastIndex = i;
    const match =
      /[A-Za-z_\\]/.test(ch) && !/[\w.$]/.test(formula[i - 1] ?? '') && WORD.exec(formula);
    if (!match) continue;
    const name = match[0].toUpperCase().replace(/^_XLFN\./, '');
    i += match[0].length - 1;
    if (!EMPTY_BLIND.has(name) || formula[i + 1] !== '(') continue;
    const { texts } = argumentsOf(formula, i + 1);
    let from = i + 2;
    for (const text of texts) {
      const range = WRITTEN_RANGE.test(text) ? writtenArea(text) : undefined;
      if (range && (range.area.r2 > extent.rows || range.area.c2 > extent.cols)) {
        const { r1, c1 } = range.area;
        const r2 = Math.max(r1, Math.min(range.area.r2, extent.rows));
        const c2 = Math.max(c1, Math.min(range.area.c2, extent.cols));
        cuts.push({
          from,
          to: from + text.length,
          text: `${range.prefix}${toA1(r1, c1)}:${toA1(r2, c2)}`,
        });
      }
      from += text.length + 1;
    }
  }
  if (cuts.length !== new Set([...pastRows, ...pastCols]).size) return formula;
  let out = formula;
  for (const cut of cuts.toSorted((a, b) => b.from - a.from))
    out = out.slice(0, cut.from) + cut.text + out.slice(cut.to);
  return out;
}

/**
 * The formula as HyperFormula should read it. TRUE and FALSE written bare
 * are Excel's logical values, and HyperFormula takes them for names it does
 * not know (#NAME?), so VLOOKUP(…,FALSE) and IF(…,TRUE,FALSE) were never
 * recalculated: they are written TRUE() and FALSE(), which it reads (found
 * by the right-or-marked guard). And what Excel takes as arrays is taken so
 * (review 8, item 11): HyperFormula evaluates SUMPRODUCT's arguments
 * one value at a time ((A1:A3>1)*B1:B3 is 0), and Excel always as arrays, so
 * each SUMPRODUCT goes inside HyperFormula's ARRAYFORMULA. So does a CHOOSE
 * an aggregate sums (SUM(CHOOSE(2,A1:A3,B1:B3))), which Excel reads as the
 * range chosen, when its index is a number or one cell, so no array can
 * change what it chooses. SUM(IF(…)) and SUM(A1:A3*B1:B3) outside an array
 * formula are not: an older Excel takes one cell of each range there, and
 * calibration marks them when the two differ. INDEX(range,0,n), a whole
 * column of a range, which HyperFormula refuses (#VALUE!), is read as that
 * column when the range is written out and n is a number (wholeLine). A
 * range a function stretches is written out stretched (withStretchedRanges).
 */
export function forHyperFormula(stored: string): string {
  // as Excel shows it: HyperFormula knows IFS, not _xlfn.IFS (stored-form.ts)
  const written = displayFormula(stored);
  if (!/SUMPRODUCT|CHOOSE|INDEX|TRUE|FALSE|SUMIF|AVERAGEIF|LOOKUP/i.test(written)) return written;
  const formula = /SUMIF|AVERAGEIF|LOOKUP/i.test(written) ? withStretchedRanges(written) : written;
  let out = '';
  // for each open bracket: the function it calls, and whether it was wrapped
  const calls: Array<{ name: string; wrapped: boolean }> = [];
  let word = '';
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      const end = literalEnd(formula, i);
      out += formula.slice(i, end + 1);
      i = end;
      word = '';
      continue;
    }
    WORD.lastIndex = i;
    const match =
      /[A-Za-z_\\]/.test(ch) && !/[\w.$]/.test(formula[i - 1] ?? '') && WORD.exec(formula);
    if (match) {
      word = match[0];
      out += word;
      i += word.length - 1;
      // a logical value, not a function, a sheet's name or a name's part
      const next = formula[i + 1] ?? '';
      if (
        /^(?:TRUE|FALSE)$/i.test(word) &&
        next !== '(' &&
        next !== '!' &&
        formula[i - word.length] !== '['
      )
        out += '()';
      continue;
    }
    if (ch === '(') {
      const name = word.toUpperCase().replace(/^_XLFN\./, '');
      const parent = calls.at(-1)?.name ?? '';
      const args = name === 'INDEX' || name === 'CHOOSE' ? argumentsOf(formula, i) : undefined;
      // INDEX(O20:Q20,,$H$16): a row or column left out, or 0, is all of them to Excel, and
      // HyperFormula refuses it (#VALUE!) unless wholeLine writes the call out. Over a range of one
      // row (or column) it is that row: written 1 (E3: 47 of the 56 places where one real
      // workbook's calculation first parted from Excel's, feeding 12,628 formulas marked).
      // Otherwise left out is 0, for wholeLine
      const texts =
        name === 'INDEX' && args && wholeLine(args.texts.map(forHyperFormula)) === undefined
          ? indexWithLinesGiven(args.texts)
          : undefined;
      if (texts && args) {
        const given = texts.map(forHyperFormula);
        out =
          out.slice(0, out.length - word.length) +
          (wholeLine(given) ?? `${word}(${given.join(',')})`);
        i = args.close;
        word = '';
        continue;
      }
      const line =
        name === 'INDEX' && args ? wholeLine(args.texts.map(forHyperFormula)) : undefined;
      if (line !== undefined && args) {
        out = out.slice(0, out.length - word.length) + line;
        i = args.close;
        word = '';
        continue;
      }
      const wrapped =
        name === 'SUMPRODUCT' ||
        (name === 'CHOOSE' && AGGREGATES.has(parent) && ONE_VALUE.test(args?.texts[0] ?? ''));
      if (wrapped) out = `${out.slice(0, out.length - word.length)}ARRAYFORMULA(${word}`;
      calls.push({ name, wrapped });
      out += ch;
    } else if (ch === ')') {
      out += calls.pop()?.wrapped ? '))' : ')';
    } else out += ch;
    word = '';
  }
  return out;
}

function toHyperFormula(
  cell: { formula?: string; value: CellValue },
  quoted: Map<string, string>,
  date1904: boolean,
  extent?: Extent,
): RawCellContent {
  if (cell.formula)
    return '=' + forHyperFormula(extent ? withRangesCut(cell.formula, extent) : cell.formula);
  const raw = calcValue(cell.value, date1904);
  // an error constant goes in as its text, which HyperFormula reads as that error
  if (typeof raw !== 'string' || isError(cell.value)) return raw;
  // a leading apostrophe keeps text that looks like a number or a formula as
  // text; made once per text, since HyperFormula keeps a copy of each it gets
  let text = quoted.get(raw);
  if (text === undefined) {
    text = "'" + raw;
    quoted.set(raw, text);
  }
  return text;
}

/** For each row of a sheet holding cells, its last column; and the last row. */
function rowEnds(sheet: SheetModel): { ends: Map<number, number>; height: number; width: number } {
  const ends = new Map<number, number>();
  let height = 0;
  let width = 0;
  for (const cell of cellList(sheet)) {
    if (cell.c > (ends.get(cell.r) ?? 0)) ends.set(cell.r, cell.c);
    if (cell.r > height) height = cell.r;
    if (cell.c > width) width = cell.c;
  }
  return { ends, height, width };
}

/**
 * A sheet as HyperFormula reads it: one array per row down to the last row
 * holding a cell, each only as long as its last cell, and one shared empty
 * array for all the rows without cells. HyperFormula reads every position of
 * every row, so `recalcWork` counts them.
 */
export function sheetGrid(
  sheet: SheetModel,
  quoted: Map<string, string>,
  date1904: boolean,
  extent?: Extent,
  /** cells typed or changed: each given as its formula, never as its stored value (`heldAsStored`) */
  edited?: ReadonlySet<string>,
): RawCellContent[][] {
  const { ends, height } = rowEnds(sheet);
  const empty: RawCellContent[] = [];
  const grid = Array.from({ length: height }, (): RawCellContent[] => empty);
  for (const [r, end] of ends)
    grid[r - 1] = Array.from({ length: end }, (): RawCellContent => null);
  for (const cell of cellList(sheet))
    grid[cell.r - 1][cell.c - 1] = toHyperFormula(
      heldAsStored(cell, sheet.name) && !edited?.has(positionKey(sheet.name, cell.r, cell.c))
        ? { value: cell.value }
        : cell,
      quoted,
      date1904,
      extent,
    );
  return grid;
}

// ---------------------------------------------------------------------------
// Counting the work, with HyperFormula's own parser
// ---------------------------------------------------------------------------

/** HyperFormula's address of a cell: sheet id, 0-based row and column. */
interface Address {
  sheet: number;
  row: number;
  col: number;
}

interface AstNode {
  type: string;
  procedureName?: string;
  args?: AstNode[] | AstNode[][];
  left?: AstNode;
  right?: AstNode;
  value?: unknown;
  expression?: AstNode;
}

interface ArraySize {
  width: number;
  height: number;
  isRef: boolean;
}

interface Dependency {
  absolutize(base: Address): unknown;
}

interface Metadata {
  parameters?: Array<{ argumentType: string }>;
  repeatLastArgs?: number;
  expandRanges?: boolean;
  vectorizationForbidden?: boolean;
  enableArrayArithmeticForArguments?: boolean;
}

/** The parts of a HyperFormula instance the count uses: its parser, array sizes and function list. */
interface Internals {
  parser: {
    parse(
      text: string,
      address: Address,
    ): { ast: AstNode; errors: unknown[]; dependencies: Dependency[] };
    cache: { cache: Map<unknown, unknown> };
  };
  predictor: {
    checkArraySize(ast: AstNode, address: Address): ArraySize;
    checkArraySizeForAst(
      ast: AstNode,
      state: { formulaAddress: Address; arraysFlag: boolean },
    ): ArraySize;
  };
  registry: { getMetadata(name: string): Metadata | undefined };
}

/**
 * HyperFormula's parser, array size predictor and function registry, which
 * it keeps in private fields (version 3.5): the count reads formulas exactly
 * as evaluation will.
 */
function internalsOf(hf: HyperFormula): Internals {
  const fields = hf as unknown as Record<string, Record<string, Record<string, unknown>>>;
  return {
    parser: fields['_parser'] as unknown as Internals['parser'],
    predictor: fields['_crudOperations']['operations'][
      'arraySizePredictor'
    ] as unknown as Internals['predictor'],
    registry: fields['_functionRegistry'] as unknown as Internals['registry'],
  };
}

/** A cell or a range, as a dependency comes out of HyperFormula's parser. */
interface CellAt {
  sheet: number;
  row: number;
  col: number;
}

const isCell = (x: unknown): x is CellAt =>
  typeof x === 'object' && x !== null && 'sheet' in x && 'row' in x && 'col' in x;

const isRange = (x: unknown): x is { start: CellAt; end: CellAt } =>
  typeof x === 'object' &&
  x !== null &&
  'start' in x &&
  'end' in x &&
  isCell(x.start) &&
  isCell(x.end);

const BINARY = new Set([
  'CONCATENATE_OP',
  'EQUALS_OP',
  'NOT_EQUAL_OP',
  'GREATER_THAN_OP',
  'LESS_THAN_OP',
  'GREATER_THAN_OR_EQUAL_OP',
  'LESS_THAN_OR_EQUAL_OP',
  'PLUS_OP',
  'MINUS_OP',
  'TIMES_OP',
  'DIV_OP',
  'POWER_OP',
]);
const UNARY = new Set(['MINUS_UNARY_OP', 'PLUS_UNARY_OP', 'PERCENT_OP']);

/**
 * Counts what evaluating formulas costs beyond reading their references:
 * every array a formula makes on the way (an operator or a function over
 * ranges inside SUMPRODUCT, ARRAYFORMULA, FILTER...), a function repeated
 * over an array, and the functions whose work grows faster than their input
 * (MMULT, UNIQUE, SORT, MAXPOOL, MEDIANPOOL). Sizes are HyperFormula's own
 * predictions; an endless one (from a whole column or row) is cut at
 * `maxHeight` or `maxWidth`, the largest sheet the formula references.
 */
class ArrayCost {
  maxHeight = 1;
  maxWidth = 1;
  address: Address = { sheet: 0, row: 0, col: 0 };

  constructor(private readonly hf: Internals) {}

  size(node: AstNode, arrays: boolean): { width: number; height: number } {
    const size = this.hf.predictor.checkArraySizeForAst(node, {
      formulaAddress: this.address,
      arraysFlag: arrays,
    });
    // a whole column or row is predicted endless; the calculation engine cuts it at its sheet
    return {
      width: Number.isFinite(size.width) ? size.width : this.maxWidth,
      height: Number.isFinite(size.height) ? size.height : this.maxHeight,
    };
  }

  private area(node: AstNode, arrays: boolean): number {
    const { width, height } = this.size(node, arrays);
    return width * height;
  }

  cost(node: AstNode, arrays: boolean): number {
    if (node.type === 'FUNCTION_CALL') return this.functionCost(node, arrays);
    if (BINARY.has(node.type) && node.left && node.right) {
      const parts = this.cost(node.left, arrays) + this.cost(node.right, arrays);
      return arrays ? parts + this.made(node, arrays) : parts;
    }
    if (UNARY.has(node.type) && node.value && typeof node.value === 'object') {
      const part = this.cost(node.value as AstNode, arrays);
      return arrays ? part + this.made(node, arrays) : part;
    }
    if (node.type === 'PARENTHESES' && node.expression) return this.cost(node.expression, arrays);
    if (node.type === 'ARRAY' && Array.isArray(node.args)) {
      let total = this.made(node, arrays);
      for (const row of node.args as AstNode[][])
        for (const item of row) total += this.cost(item, arrays);
      return total;
    }
    return 0;
  }

  /** The cells of the array a node makes, when it makes one. */
  private made(node: AstNode, arrays: boolean): number {
    const area = this.area(node, arrays);
    return area > 1 ? area : 0;
  }

  private functionCost(node: AstNode, arrays: boolean): number {
    const name = node.procedureName ?? '';
    const args = (node.args ?? []) as AstNode[];
    const metadata = this.hf.registry.getMetadata(name);
    const argArrays = arrays || !!metadata?.enableArrayArithmeticForArguments;
    let total = 0;
    for (const arg of args) total += this.cost(arg, argArrays);
    const made = this.made(node, arrays);
    total += made;
    if (made > 1 && arrays && metadata?.parameters && !metadata.expandRanges)
      total += made * this.rangeArgumentCells(args, metadata, argArrays);
    switch (name) {
      case 'MMULT': {
        if (args.length < 2) break;
        const a = this.size(args[0], true);
        const b = this.size(args[1], true);
        total += a.height * a.width * b.width;
        break;
      }
      case 'UNIQUE': {
        if (!args.length) break;
        const { width, height } = this.size(args[0], true);
        // each row (or column) is compared with every distinct one before it
        total += Math.max(height * height * width, width * width * height) / 2;
        break;
      }
      case 'SORT': {
        if (!args.length) break;
        const n = this.area(args[0], true);
        total += n * Math.ceil(Math.log2(n + 1));
        break;
      }
      case 'MAXPOOL':
      case 'MEDIANPOOL': {
        if (!args.length) break;
        const { width, height } = this.size(args[0], true);
        const window =
          args[1]?.type === 'NUMBER' && typeof args[1].value === 'number'
            ? args[1].value
            : Math.min(width, height);
        total += Math.max(made, 1) * window * window;
        break;
      }
    }
    return total;
  }

  /** The cells of the arguments a function reads whole each time it is repeated over an array. */
  private rangeArgumentCells(args: AstNode[], metadata: Metadata, arrays: boolean): number {
    const parameters = metadata.parameters ?? [];
    const repeat = metadata.repeatLastArgs ?? 0;
    let total = 0;
    args.forEach((arg, i) => {
      const definition =
        i < parameters.length || repeat <= 0
          ? parameters[i]
          : parameters[parameters.length - repeat + ((i - parameters.length) % repeat)];
      if (definition?.argumentType === 'RANGE' || definition?.argumentType === 'ANY')
        total += this.area(arg, arrays);
    });
    return total;
  }
}

const recalcWorks = new WeakMap<WorkbookModel, FormulaWork | null>();

/** Work beyond any budget, for a count stopped early. */
const BEYOND: FormulaWork = { references: Infinity, emptyCells: Infinity, work: Infinity };

/**
 * The work recalculating a model makes, as HyperFormula would do it: the
 * positions it reads, the cells each formula references (whole columns and
 * rows at the used size of their sheet), the arrays formulas make and fill,
 * and the empty cells referenced. Counted once per model; null when
 * HyperFormula cannot even hold the model's sheets.
 */
export function recalcWork(model: WorkbookModel): FormulaWork | null {
  if (recalcWorks.has(model)) return recalcWorks.get(model) ?? null;
  const work = countRecalcWork(model);
  recalcWorks.set(model, work);
  return work;
}

function countRecalcWork(written: WorkbookModel): FormulaWork | null {
  const model = readableByHyperFormula(written);
  const limit = FORMULA_WORK_BUDGET * REFERENCES_PER_UNIT;
  const tally = new WorkTally(limit, true);
  const extents = model.sheets.map((sheet) => rowEnds(sheet));
  // HyperFormula reads every row of a sheet and every position of each row
  for (const { ends, height } of extents) {
    let reads = height;
    for (const end of ends.values()) reads += end;
    tally.addReads(reads);
  }
  if (tally.references > limit) return BEYOND;
  let hf: HyperFormula;
  try {
    // an engine holding the sheets' names only, for its parser
    hf = engineHolding(`count ${!!model.date1904}`, config(!!model.date1904), {
      sheets: model.sheets.map((sheet) => [sheet.name, []] as const),
      namesKey: '',
      addNames: () => undefined,
    });
  } catch {
    return null;
  }
  let healthy = false;
  try {
    // what the parser cached for another workbook's sheets is not this one's
    internalsOf(hf).parser.cache.cache.clear();
    const work = countFormulas(model, hf, extents, tally);
    healthy = true;
    return work;
  } catch {
    // a formula the parser cannot take: the calculation engine could not either
    return null;
  } finally {
    releaseEngine(hf, healthy);
  }
}

/** Counts the formulas of a model into the tally, stopping as soon as it is beyond the budget. */
function countFormulas(
  model: WorkbookModel,
  hf: HyperFormula,
  extents: Array<{ height: number; width: number }>,
  tally: WorkTally,
): FormulaWork {
  const internals = internalsOf(hf);
  const { parser, predictor } = internals;
  const arrays = new ArrayCost(internals);
  // HyperFormula's sheet ids for the model's sheets, and back
  const byId = new Map<number, { sheet: SheetModel; height: number; width: number }>();
  const ids = model.sheets.map((sheet, i) => {
    const id = must(hf.getSheetId(sheet.name), `HyperFormula sheet for “${sheet.name}”`);
    byId.set(id, { sheet, height: extents[i].height, width: extents[i].width });
    return id;
  });
  let parsed = 0;
  const extent = extentOf(model);
  for (const [i, sheet] of model.sheets.entries()) {
    for (const cell of cellList(sheet)) {
      if (!cell.formula) continue;
      if (++parsed % PARSE_CACHE_FORMULAS === 0) parser.cache.cache.clear();
      const address: Address = { sheet: ids[i], row: cell.r - 1, col: cell.c - 1 };
      // counted as the calculation engine is given it: ranges past the data cut where they may be
      const { ast, errors, dependencies } = parser.parse(
        '=' + withRangesCut(displayFormula(cell.formula), extent),
        address,
      );
      if (errors.length) continue;
      arrays.maxHeight = 1;
      arrays.maxWidth = 1;
      const boxes: Array<[string, Box]> = [];
      for (const dependency of dependencies) {
        const box = dependencyBox(byId, dependency.absolutize(address), arrays);
        if (box) boxes.push(box);
      }
      arrays.address = address;
      // a range read again is weighed by the functions reading this formula's ranges
      const weight = boxes.length ? readWeight(ast, arrays) : 1;
      for (const [sheetKey, box] of boxes) tally.add(sheetKey, box, weight);
      tally.addReads(arrays.cost(ast, false));
      // an array formula fills its whole output; one HyperFormula cannot place costs nothing
      const output = predictor.checkArraySize(ast, address);
      const area = output.width * output.height;
      if (!output.isRef && Number.isFinite(area) && area > 1) tally.addEmpty(area - 1);
      if (tally.beyond()) return BEYOND;
    }
  }
  return tally.finish((sheetKey) => byId.get(Number(sheetKey))?.sheet);
}

/**
 * What reading a range costs HyperFormula 3.5 per call, by the function
 * that reads it, against the costliest kind measured (the conditional
 * functions, about 0.25 microseconds a cell): `area` per cell of the range,
 * `lines` per row a lookup searches (per column for HLOOKUP). Measured with
 * the workbook's own settings, 2,000 to 8,000 calls over ranges of 2,000 to
 * 8,000 rows and 1 to 8 columns, time growing with calls times cells in each:
 *   COUNTIF 0.25, SUMIF and SUMIFS 0.15, COUNTIFS 0.17 a cell;
 *   VLOOKUP, MATCH (exact) 0.13 a row searched and 0.017 a cell;
 *   INDEX 0.04, SUMPRODUCT 0.08 a cell (each call reads its range whole);
 *   SUM, AVERAGE, MAX 0.03 to 0.04 a cell.
 * A function not measured counts as the costliest.
 */
const READ_COSTS: Record<string, { area: number; lines?: 'rows' | 'columns' }> = {
  ...Object.fromEntries(
    ['VLOOKUP', 'MATCH', 'XMATCH', 'XLOOKUP', 'LOOKUP'].map((name) => [
      name,
      { area: 0.08, lines: 'rows' as const },
    ]),
  ),
  HLOOKUP: { area: 0.08, lines: 'columns' },
  INDEX: { area: 0.2 },
  SUMPRODUCT: { area: 0.4 },
  ...Object.fromEntries(
    ['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA'].map((name) => [name, { area: 0.16 }]),
  ),
};
/** What a lookup costs per row (or column) it searches, against the costliest kind. */
const LINE_COST = 0.6;

/** The range references of an AST, each with the function whose argument it is (innermost). */
function rangesRead(node: AstNode, reader: string, out: Array<[string, AstNode]>): void {
  if (node.type === 'CELL_RANGE' || node.type === 'COLUMN_RANGE' || node.type === 'ROW_RANGE') {
    out.push([reader, node]);
    return;
  }
  if (node.type === 'FUNCTION_CALL') {
    for (const arg of (node.args ?? []) as AstNode[])
      rangesRead(arg, node.procedureName ?? '', out);
    return;
  }
  if (node.left) rangesRead(node.left, reader, out);
  if (node.right) rangesRead(node.right, reader, out);
  if (node.expression) rangesRead(node.expression, reader, out);
  if (node.value && typeof node.value === 'object' && 'type' in node.value)
    rangesRead(node.value as AstNode, reader, out);
  if (node.type === 'ARRAY' && Array.isArray(node.args))
    for (const row of node.args as AstNode[][])
      for (const item of row) rangesRead(item, reader, out);
}

/**
 * What reading a formula's ranges again costs per cell, against the
 * costliest kind (1): the cost of each range by the function reading it,
 * over their cells. 1 when it reads no range.
 */
function readWeight(ast: AstNode, arrays: ArrayCost): number {
  const ranges: Array<[string, AstNode]> = [];
  rangesRead(ast, '', ranges);
  let cells = 0;
  let cost = 0;
  for (const [reader, node] of ranges) {
    const { width, height } = arrays.size(node, false);
    const area = width * height;
    const known = READ_COSTS[reader];
    cells += area;
    if (!known) cost += area;
    else
      cost +=
        known.area * area +
        (known.lines ? LINE_COST * (known.lines === 'rows' ? height : width) : 0);
  }
  return cells ? Math.min(1, cost / cells) : 1;
}

/** A dependency's cells, a whole column or row cut at the used size of its sheet; undefined for a name. */
function dependencyBox(
  byId: Map<number, { sheet: SheetModel; height: number; width: number }>,
  dependency: unknown,
  arrays: ArrayCost,
): [string, Box] | undefined {
  let start: CellAt;
  let end: CellAt;
  if (isRange(dependency)) ({ start, end } = dependency);
  else if (isCell(dependency)) start = end = dependency;
  else return undefined; // a name: the calculation engine is not given any
  const sheet = byId.get(start.sheet);
  if (!sheet || start.sheet !== end.sheet) return undefined;
  arrays.maxHeight = Math.max(arrays.maxHeight, sheet.height);
  arrays.maxWidth = Math.max(arrays.maxWidth, sheet.width);
  const r1 = Math.min(start.row, end.row) + 1;
  const c1 = Math.min(start.col, end.col) + 1;
  const r2 = Math.min(
    Math.max(start.row, end.row) + 1,
    Number.isFinite(end.row) ? MAX_ROW : sheet.height,
  );
  const c2 = Math.min(
    Math.max(start.col, end.col) + 1,
    Number.isFinite(end.col) ? MAX_COL : sheet.width,
  );
  if (r2 < r1 || c2 < c1) return undefined;
  return [String(start.sheet), { r1, c1, r2, c2 }];
}

/**
 * How many times the budget allows the calculation engine to evaluate a
 * workbook in one operation: an edit evaluates it before the change (to
 * calibrate) and after. An operation evaluating it more often has the budget
 * shared out: a merge calibrates against each of its three files and
 * evaluates the result, four times, so it has half (measured at the tenth
 * review's SUMIFS summary, 300 SUMIFS over two whole columns of 50,000
 * rows, just inside the budget: 7 seconds an evaluation, 14 for an edit and
 * 33 for a merge, over the bar's 30).
 */
export const BUDGET_EVALUATIONS = 2;

/**
 * The sentence to show instead of recalculated values, or null when the
 * model is recalculated by an operation evaluating it `evaluations` times
 * (BUDGET_EVALUATIONS, an edit's, unless said).
 */
export function recalcNotice(
  model: WorkbookModel,
  evaluations = BUDGET_EVALUATIONS,
): string | null {
  const work = recalcWork(model);
  if (!work) return RECALC_FAILED;
  const budget =
    (FORMULA_WORK_BUDGET * BUDGET_EVALUATIONS) / Math.max(BUDGET_EVALUATIONS, evaluations);
  if (!(work.work <= budget)) return RECALC_SKIPPED;
  return textHeld(model) <= TEXT_BUDGET ? null : RECALC_TOO_MUCH_TEXT;
}

const heldTexts = new WeakMap<WorkbookModel, number>();

/** The characters of text the cells of a model hold, formulas aside, each cell counted. */
function textHeld(model: WorkbookModel): number {
  let chars = heldTexts.get(model);
  if (chars === undefined) {
    chars = 0;
    for (const sheet of model.sheets)
      for (const cell of cellList(sheet))
        if (!cell.formula && typeof cell.value === 'string') chars += cell.value.length;
    heldTexts.set(model, chars);
  }
  return chars;
}

/** Thrown out of HyperFormula when the formulas made more text than TEXT_BUDGET. */
class TooMuchText extends Error {}

/** The message of the #VALUE! the engine gives text longer than a cell holds, as Excel does: computed, not a divergence. */
const TOO_LONG = 'Text longer than a cell holds';

/** What the recalculation running now may still make, or null when none is running. */
let textLeft: { chars: number } | null = null;

/** A value a function or `&` made, counted while a recalculation runs: past MAX_TEXT, #VALUE!. */
function counted(value: unknown): unknown {
  if (textLeft === null || typeof value !== 'string') return value;
  textLeft.chars -= value.length;
  if (textLeft.chars < 0) throw new TooMuchText();
  return value.length > MAX_TEXT ? new CellError(ErrorType.VALUE, TOO_LONG) : value;
}

type Method = (this: unknown, ...args: unknown[]) => unknown;

/** Whether an error is JavaScript refusing to make a string that long. */
const isTooLongForJs = (error: unknown): boolean =>
  error instanceof RangeError && error.message === 'Invalid string length';

let textCounted = false;

/**
 * Has HyperFormula pass the values its functions and its `&` make through
 * `counted`, element by element over arrays: every text a formula makes
 * comes from one of the two. It hooks a method of two of its classes
 * (version 3.5), once; outside a recalculation they do what they did.
 */
function countText(): void {
  if (textCounted) return;
  const plugin = FunctionPlugin.prototype as unknown as Record<string, Method>;
  const single = plugin['calculateSingleCellOfResultArray'];
  // an empty engine, only to reach its classes: no workbook, so no date system of one
  const hf = HyperFormula.buildEmpty(config(false));
  const fields = hf as unknown as Record<string, Record<string, object>>;
  const interpreter = Object.getPrototypeOf(fields['_evaluator']['interpreter']) as Record<
    string,
    Method
  >;
  hf.destroy();
  const binary = interpreter['binaryRangeWrapper'];
  if (typeof single !== 'function' || typeof binary !== 'function')
    throw new Error('HyperFormula no longer has the methods the text count hooks');
  plugin['calculateSingleCellOfResultArray'] = function (this: unknown, ...args: unknown[]) {
    try {
      return counted(single.apply(this, args));
    } catch (error) {
      // text longer than JavaScript holds (REPT of a large count): longer than a cell holds too
      if (textLeft !== null && isTooLongForJs(error))
        return new CellError(ErrorType.VALUE, TOO_LONG);
      throw error;
    }
  };
  interpreter['binaryRangeWrapper'] = function (this: unknown, op: unknown, ...args: unknown[]) {
    const concat = (this as { concatOp?: unknown }).concatOp;
    if (op !== concat || typeof op !== 'function') return binary.call(this, op, ...args);
    // a number joined to text is written as Excel writes it (excel-rounding.ts)
    const made = (left: unknown, right: unknown): unknown =>
      counted(op(asExcelText(left), asExcelText(right)));
    return binary.call(this, made, ...args);
  };
  textCounted = true;
}

/**
 * HyperFormula's dependency graph, for the formulas it holds whole: those the
 * reader found simple (references, literals, operators, functions), calling
 * only functions for which a test showed the graph complete (graph-trust.ts),
 * and parsed (a formula it could not read has no edges). The reader follows
 * every other formula (reads.ts `reach`).
 */
function graphOf(hf: HyperFormula): DependencyGraph {
  return {
    holds(pos, reading) {
      if (!reading.simple) return false;
      for (const name of reading.functions) if (!GRAPH_COMPLETE.has(name)) return false;
      // what reads the kind of its cells (a subtotal it skips) is not given to the engine as it
      // stands, so the engine's edges are not its own: the reader follows its formula
      if (readsAs(reading, 'kind')) return false;
      const sheet = hf.getSheetId(pos.sheet);
      if (sheet === undefined) return false;
      const value = hf.getCellValue({ sheet, row: pos.r - 1, col: pos.c - 1 });
      return !(value instanceof DetailedCellError && value.type === ErrorType.ERROR);
    },
    dependents: (starts) => fedBy(hf, starts),
  };
}

/**
 * The formulas a dependency graph cannot be trusted to see whole: those whose
 * reads are unknown or more than plain references (a name, a table, a 3-D
 * reference, a range built at run time), and the array formulas. A change of
 * structure (a moved line, a resized name) may reach any of them.
 */
export function untraceablePositions(
  model: WorkbookModel,
  reader = new FormulaReader(model),
): Pos[] {
  const out: Pos[] = [];
  for (const sheet of model.sheets)
    for (const cell of cellList(sheet)) {
      if (!cell.formula) continue;
      const reading = cell.array ? null : reader.read(sheet.name, cell.formula, cell);
      if (!reading || !reading.simple) out.push({ sheet: sheet.name, r: cell.r, c: cell.c });
    }
  return out;
}

/**
 * Gives HyperFormula the workbook's defined names, each it accepts, scoped to
 * its sheet when it is a sheet's own; a name it refuses leaves the formulas
 * using it uncomputed (#NAME?), and so not recalculated.
 */
function addNames(hf: HyperFormula, model: WorkbookModel): void {
  const names = (model.names ?? []).filter(
    (name) => !name.name.startsWith('_xlnm.') && !name.formula.includes('#REF!'),
  );
  if (!names.length) return;
  hf.batch(() => {
    for (const name of names) {
      const scope = name.scope === undefined ? undefined : hf.getSheetId(name.scope);
      if (name.scope !== undefined && scope === undefined) continue;
      const expression = '=' + forHyperFormula(name.formula);
      try {
        if (hf.isItPossibleToAddNamedExpression(name.name, expression, scope))
          hf.addNamedExpression(name.name, expression, scope);
      } catch {
        // refused: formulas using it stay #NAME?, kept and marked as not recalculated
      }
    }
  });
}

/** The most cells of a range `blankByPosition` looks through; a larger one counts as holding a blank. */
const BLANK_LOOK = 100_000;

/**
 * Whether a formula gives a range to a function that reads it by position
 * without being declared to (`Reading.byPosition`: SERIESSUM's coefficients,
 * NPV's cash flows) and the range holds an empty cell. Calibration cannot
 * vouch for it: the unchanged inputs may hold no blank, and HyperFormula
 * skips one where Excel may count it where it stands (SERIESSUM(2,0,1,A1:A4)
 * over 1, empty, 1, 1: 7 against Excel's 13, the tenth review). Such a
 * formula keeps Excel's value, marked.
 */
function blankByPosition(model: Workbook, reading: Reading | null): boolean {
  if (!reading?.byPosition) return false;
  for (const area of reading.areas) {
    const cells = (area.r2 - area.r1 + 1) * (area.c2 - area.c1 + 1);
    if (cells <= 1) continue;
    if (cells > BLANK_LOOK) return true;
    const sheet = model.sheets.find((one) => one.name.toLowerCase() === area.sheet);
    if (!sheet) return true;
    for (let r = area.r1; r <= area.r2; r++)
      for (let c = area.c1; c <= area.c2; c++)
        if (isEmptyCell(sheet.cells[cellKey(r, c)])) return true;
  }
  return false;
}

/**
 * Whether a formula reads, on the inputs as they are now, one of the
 * functions the engine computes otherwise than Excel on such inputs
 * (unsure-inputs.ts): an approximate lookup over a line not in order, AND or
 * PRODUCT of nothing, day 0 and the rest. One of them reached only through a
 * defined name is taken as unsure.
 */
function unsureInputs(
  formula: string,
  sheetName: string,
  reading: Reading | null,
  sheets: ReadonlyMap<string, SheetModel>,
  hidden: (sheet: string) => ReadonlySet<number>,
  computed: unknown,
  /** each formula's value as the engine computed it, which the input rules read */
  inputs?: ComputedValue,
): boolean {
  const calls = reading?.functions;
  if (!calls || ![...calls].some((name) => UNSURE_FUNCTIONS.has(name))) return false;
  // COUNTIF and COUNTIFS are never an error in Excel: a criterion calculated to one is counted
  if ((calls.has('COUNTIF') || calls.has('COUNTIFS')) && computed instanceof DetailedCellError)
    return true;
  const readsHidden = reading.areas.some((area) => {
    const rows = hidden(area.sheet);
    if (!rows.size) return false;
    for (const r of rows) if (r >= area.r1 && r <= area.r2) return true;
    return false;
  });
  if (unsureOnInputs(formula, sheetName, sheets, readsHidden, inputs)) return true;
  const written = formula.toUpperCase();
  return [...calls].some(
    (name) =>
      UNSURE_FUNCTIONS.has(name) &&
      name !== 'SUBTOTAL' &&
      name !== 'AGGREGATE' &&
      // INDEX is read where it is written: a name's own (a range ended by INDEX) is not unsure
      name !== 'INDEX' &&
      !new RegExp(`(?<![\\w.])(?:_XLFN\\.)?${name}\\(`).test(written),
  );
}

/**
 * Whether the engine could not compute a formula: an array formula (it would
 * evaluate it as one value), a function whose results are known to differ
 * from Excel's, or an error Excel did not store for it. `calibrated`: the
 * engine reproduced Excel's stored value for this formula on the unchanged
 * inputs (`calibrate`), so only what calibration cannot see is left: the
 * differences that show on some inputs only (INPUT_DEPENDENT), and #VALUE! or
 * #NUM! on the new inputs. Otherwise, today's whole list: those, the
 * differences that show on any input (SEEN_BY_CALIBRATION), and #NAME? (a
 * function the engine does not implement) and #ERROR! (a formula it cannot
 * read). The oracle against Excel's stored values (recalc-excel.test.ts) holds
 * the classes.
 */
function cannotCompute(
  computed: unknown,
  cell: CellModel,
  reading: Reading | null,
  calibrated = false,
): boolean {
  if (cell.array) return true;
  if (cell.formula && INPUT_DEPENDENT.test(cell.formula)) return true;
  // the same functions reached through a defined name
  const calls = reading?.functions ?? new Set<string>();
  if ([...calls].some((name) => INPUT_DEPENDENT_FUNCTIONS.has(name))) return true;
  if (!calibrated && [...calls].some((name) => SEEN_BY_CALIBRATION.has(name))) return true;
  if (!(computed instanceof DetailedCellError)) return false;
  if (computed.message === TOO_LONG) return false;
  // an error from the engine not reading the formula as Excel does is never Excel's
  if (MISREAD.test(computed.message)) return true;
  // an error Excel does not have (#CYCLE!: a circular reference, which Excel may iterate)
  if (!EXCEL_ERRORS.has(computed.value)) return true;
  if (!(calibrated ? INPUT_ERRORS : DIVERGENT_ERRORS).has(computed.value)) return false;
  return !(isError(cell.value) && cell.value.error === computed.value);
}

/**
 * What the engine says of an error that comes from its reading of the
 * formula, not from computing it: a syntax it does not know (Parsing
 * error.), and a sheet it does not have, which Excel never stores (its
 * reference would be #REF! in the text): a name it reads otherwise, such as
 * a quoted 3-D reference; and a function given a number of arguments
 * Excel would not have stored (=ISBLANK()). Checked over every form of
 * formula in reference-forms.test.ts.
 */
const MISREAD = /^(?:Parsing error\b|Sheet does not exist\b|Wrong number of arguments\b)/;

/**
 * The errors the engine gives where Excel has a value or another error. A
 * #DIV/0!, #N/A, #REF! or #NULL! it computes is Excel's too.
 */
const DIVERGENT_ERRORS = new Set(['#NAME?', '#ERROR!', '#VALUE!', '#NUM!']);

/**
 * Of those, the ones that hang on the inputs, so a formula calibration found
 * computed as Excel computes it can still give one where Excel has a value: a
 * text where a number is taken, a range where Excel takes one cell.
 */
const INPUT_ERRORS = new Set(['#VALUE!', '#NUM!']);

/**
 * Functions Excel computes by iterating to a tolerance, which the engine
 * computes, but not to Excel's digits: XIRR, whose iteration Excel stops
 * about 1e-8 from the exact rate, and the inverse distributions found by
 * search. IRR and RATE are not among them: Excel iterates them to the last
 * digit, and every one Excel stored in the real files is reproduced
 * (financial.test.ts). The engine's T.INV(0.975,10) is
 * 2.22813884246865, the exact 2.22813885198627; CHISQ.INV(0.95,1)
 * 3.84145882064506, the exact 3.84145882069412 (1.95996398454005 squared).
 * NORM.INV, NORM.S.INV, LOGNORM.INV and their old names came out exact, and
 * the yields the engine does not have (#NAME?, already marked). Of the
 * functions built on an inverse, CONFIDENCE.T takes the t inverse (jstat's
 * tci), so it is marked with it (the twenty-third review, should 5);
 * CONFIDENCE.NORM takes the normal one, exact. No other function calls an
 * inverse: T.TEST, CHISQ.TEST and the rest read the distributions forward.
 */
const ITERATED: ReadonlySet<string> = new Set([
  'XIRR',
  'T.INV',
  'T.INV.2T',
  'TINV',
  'CHISQ.INV',
  'CHISQ.INV.RT',
  'CHIINV',
  'F.INV',
  'F.INV.RT',
  'FINV',
  'BETA.INV',
  'BETAINV',
  'GAMMA.INV',
  'GAMMAINV',
  'CONFIDENCE.T',
]);

/**
 * Functions the engine computes otherwise than Excel on some inputs only, so
 * calibration on the unchanged inputs cannot clear them, found by comparing
 * with the values Excel stored in real workbooks: the sums of squares
 * SUMX2MY2, SUMX2PY2 and SUMXMY2, DEVSQ and AVEDEV (Excel's error when their
 * ranges hold no number, the engine's 0), and T or CONCATENATE given a range
 * (Excel takes the cell in the formula's row or column, the engine the first
 * or all). A formula using one keeps Excel's value, marked as not recalculated
 * when a change feeds it.
 *
 * Also the functions Excel computes by iterating until within a tolerance:
 * its result is where its own iteration stopped, which the engine does not
 * reproduce to 15 digits (ITERATED). XIRR in the equity-returns form of the
 * 200-workbook calibration: Excel stored 0.10699663758277894, about 1e-8 from
 * the cash flows' exact rate 0.10699663867161531, which the engine computes.
 * And ISFORMULA or FORMULATEXT given what is not a cell written out
 * (ISFORMULA(INDEX(Field,1,1))): Excel takes the reference INDEX returns, the
 * engine gives #N/A (CERS3's Validator, Excel TRUE).
 */
const INPUT_DEPENDENT = new RegExp(
  [
    String.raw`(?<![\w.])(?:SUMX2MY2|SUMX2PY2|SUMXMY2|DEVSQ|AVEDEV)\(`,
    String.raw`(?<![\w.])(?:T|CONCATENATE)\([^)]*:`,
    String.raw`(?<![\w.])(?:_XLFN\.)?(?:${[...ITERATED].map((name) => name.replaceAll('.', '\\.')).join('|')})\(`,
    String.raw`(?<![\w.])(?:_XLFN\.)?(?:ISFORMULA|FORMULATEXT)\((?!\s*(?:'(?:[^']|'')+'!|[\w.]+!)?\$?[A-Z]{1,3}\$?\d+\s*\))`,
  ].join('|'),
  'i',
);

/**
 * Functions the engine computes otherwise than Excel on any input, which
 * calibration sees (Excel's stored value is not reproduced): ISREF (always
 * FALSE in the engine) and ISLOGICAL of a constant. They count only where a
 * formula cannot be calibrated.
 */
const SEEN_BY_CALIBRATION = new Set(['ISREF', 'ISLOGICAL']);

/** The functions of INPUT_DEPENDENT, as a formula's reading names them (through a name, a range may be given). */
const INPUT_DEPENDENT_FUNCTIONS = new Set([
  'SUMX2MY2',
  'SUMX2PY2',
  'SUMXMY2',
  'DEVSQ',
  'AVEDEV',
  ...ITERATED,
]);

const STALE_SHOWN = 10;

/** Said wherever cells are marked not recalculated, naming them. */
export function notRecalculatedNotice(
  stale: Array<{ sheet: string; r: number; c: number }>,
): string {
  const names = stale
    .slice(0, STALE_SHOWN)
    .map((pos) => `${quoteSheetName(pos.sheet)}!${toA1(pos.r, pos.c)}`);
  const more = stale.length > STALE_SHOWN ? `, and ${stale.length - STALE_SHOWN} more` : '';
  const count = stale.length === 1 ? '1 formula' : `${stale.length} formulas`;
  return `${count} may be out of date: the engine cannot recalculate ${stale.length === 1 ? 'it' : 'them'} (${names.join(', ')}${more}). Excel recalculates ${stale.length === 1 ? 'it' : 'them'} when the file is opened.`;
}

/** The cells of a model marked not recalculated. */
export function staleCells(model: WorkbookModel): Pos[] {
  const out: Pos[] = [];
  for (const sheet of model.sheets)
    for (const cell of cellList(sheet))
      if (cell.stale) out.push({ sheet: sheet.name, r: cell.r, c: cell.c });
  return out;
}

/**
 * A stored version's model with the cells its write marked not recalculated
 * marked again: a file read back cannot tell which values Excel must still
 * compute, so the refs come from the write (`WriteOutcome.notRecalculated`,
 * as 'Sheet 1'!B4). The model is then treated as one straight from
 * `recalcModel` is, by the diff, the checks that read values, the merge and
 * the evidence. A ref whose cell no longer holds a formula, or is not in the
 * range a formula's array fills, is passed over; so is one naming a sheet the
 * model lacks. The model given is not changed.
 */
export function markNotRecalculated(model: WorkbookModel, refs: string[]): WorkbookModel {
  const wanted = new Map<string, Set<string>>();
  for (const ref of refs) {
    const bang = ref.lastIndexOf('!');
    if (bang < 1) continue;
    const quoted = ref.slice(0, bang);
    const sheet =
      quoted.startsWith("'") && quoted.endsWith("'") && quoted.length > 1
        ? quoted.slice(1, -1).replace(/''/g, "'")
        : quoted;
    let at: { r: number; c: number };
    try {
      at = parseA1(ref.slice(bang + 1).replace(/\$/g, ''));
    } catch {
      continue;
    }
    const key = sheet.toLowerCase();
    const cells = wanted.get(key) ?? new Set<string>();
    cells.add(cellKey(at.r, at.c));
    wanted.set(key, cells);
  }
  if (!wanted.size) return model;
  return {
    ...model,
    sheets: model.sheets.map((sheet) => {
      const keys = wanted.get(sheet.name.toLowerCase());
      if (!keys) return sheet;
      // the cells the sheet's array formulas fill, which hold Excel's values but no formula
      const filled = new Set<string>();
      for (const cell of cellList(sheet)) {
        if (!cell.formula || !cell.spill) continue;
        const range = parseRange(cell.spill);
        for (let r = range.r1; r <= range.r2; r++)
          for (let c = range.c1; c <= range.c2; c++) filled.add(cellKey(r, c));
      }
      let cells: SheetModel['cells'] | undefined;
      for (const key of keys) {
        const cell = sheet.cells[key];
        if (!cell || cell.stale || (!cell.formula && !filled.has(key))) continue;
        cells ??= { ...sheet.cells };
        cells[key] = { ...cell, stale: true };
      }
      return cells ? { ...sheet, cells } : sheet;
    }),
  };
}

/** A computed value as the model holds it. */
function modelValue(computed: unknown, cell: CellModel): CellValue {
  let value: CellValue;
  if (computed instanceof DetailedCellError) value = { error: computed.value };
  // Excel shows 0 for a formula pointing at an empty cell
  else if (computed === null || computed === undefined) value = 0;
  else value = computed as CellValue;
  // text longer than a cell holds: Excel shows #VALUE!
  if (typeof value === 'string' && value.length > MAX_TEXT) value = { error: '#VALUE!' };
  // a function HyperFormula does not implement (#NAME?), or a formula it cannot
  // read (#ERROR!, an error Excel does not have: references into tables,
  // functions saved with Excel's _xlfn. prefix): keep the value Excel cached
  if (
    isError(value) &&
    (value.error === '#NAME?' || value.error === '#ERROR!') &&
    !isError(cell.value)
  )
    value = cell.value;
  return value;
}

/**
 * Whether two numbers are at most one apart in their 15th significant digit.
 * A value Excel stored half way between two 15-digit numbers
 * (0.4856102102853215) rounds to one, and the engine's value of the same
 * sum, a bit past half way, to the other (0.485610210285322): calibration
 * called the formula failed, and everything it fed was marked (E3: 14 such
 * places in one real workbook fed 14,005 formulas). Only where the engine is
 * held to Excel's stored value (`reproduces`): never where two versions'
 * values, or a value written and the one stored, are compared.
 */
function withinLastDigit(a: number, b: number): boolean {
  const larger = Math.max(Math.abs(a), Math.abs(b));
  if (!Number.isFinite(larger) || larger === 0 || Math.sign(a) !== Math.sign(b)) return false;
  // a little over one unit, for the binary value of each side
  return Math.abs(a - b) <= 1.000_001 * 10 ** (Math.floor(Math.log10(larger)) - 14);
}

/**
 * Whether a computed value is the one Excel stored: numbers at the 15
 * significant digits Excel keeps, so a value it stored to the last bit
 * (0.30000000000000004) is kept rather than replaced by its rounding.
 */
function sameValue(a: CellValue, b: CellValue): boolean {
  if (a === b) return true;
  if (typeof a === 'number' && typeof b === 'number') return excelDigits(a) === excelDigits(b);
  if (typeof a !== 'object' || typeof b !== 'object' || a === null || b === null) return false;
  return JSON.stringify(a) === JSON.stringify(b);
}

export interface RecalcOptions {
  /**
   * The cells that differ from the file whose stored values the model holds
   * (`changedFromMain`). Given, a formula none of them feeds keeps the value
   * Excel stored for it, even where the engine computes another: Excel
   * computed it from the same cells, and the engine does not implement all of
   * Excel (TEXT with day and month names, references into tables, XLOOKUP,
   * the last digits of some functions). Absent, every formula takes the
   * engine's value.
   */
  changed?: Pos[];
  /**
   * The version whose stored values the unchanged cells hold, to calibrate
   * against (`calibrate`). Given with `changed`, a formula a change feeds
   * is recalculated only when the engine, on that version's own inputs,
   * reproduces the value Excel stored for it there. Several (a merge's
   * files): in each that holds the formula, its stored value reproduced.
   */
  calibration?: Calibration | Calibration[];
  /**
   * The rows each sheet hides (by the sheet's name, lower-cased), where the
   * model was read without its residue: SUBTOTAL 101 to 111 over one is
   * marked (unsure-inputs.ts). Absent, they are read from the residue.
   */
  hiddenRows?: ReadonlyMap<string, ReadonlySet<number>>;
  /**
   * Changed cells a merge took from the side that changed their stored value:
   * formulas held at the value Excel stored (`heldAsStored`: a link to
   * another workbook, a reference to its own cell), each with the value that
   * side's Excel stored for it. Each is given to the engine as that value, so
   * what it feeds is computed from it; the cell itself is marked, the engine
   * not having computed it. Any other changed cell is given as its formula
   * (an edit: its stored value may be the one before the edit; a merge: a
   * link whose record moved may hold another version's value), and what it
   * feeds is marked.
   * The twenty-second review, minor 1: a link the draft refreshed fed Main's
   * stale value, marked, where it could be computed.
   */
  heldTaken?: readonly Pos[];
}

/** The version a recalculated model was made from, and where its cells were in it. */
export interface Calibration {
  /** Main, or the file before an edit: its formulas' stored values are Excel's own */
  model: WorkbookModel;
  /**
   * Where the cell at (sheet, r, c) of the model recalculated is in `model`;
   * with `formula`, only when `model` holds that same formula there (its
   * references moved as the rows and columns moved). Undefined for a cell
   * `model` does not have.
   */
  origin(sheet: string, r: number, c: number, formula?: string): Pos | undefined;
}

/** What calibration found, by `positionKey` in the calibrating model. */
interface Verdicts {
  /** formulas whose stored value the engine reproduces from the same inputs */
  reproduced: Set<string>;
  /** formulas whose stored value it does not: it does not compute them as Excel does */
  failed: Set<string>;
  /**
   * Over the whole file, not only what the changes feed: each formula whose
   * stored value the engine does not reproduce, with the value it computes
   * instead (`unseenChanges`); a formula a volatile one feeds is left out.
   */
  diverged: Map<string, CellValue>;
  /** formulas the whole-file comparison could not judge: a volatile one feeds them */
  unjudged: Set<string>;
}

/** The volatile formulas of a model and every formula they feed, by `positionKey`. */
function volatileFed(
  model: WorkbookModel,
  graph: DependencyGraph,
  reader: FormulaReader,
): Set<string> {
  const volatile: Pos[] = [];
  for (const sheet of model.sheets)
    for (const cell of cellList(sheet))
      if (cell.formula && isVolatile(reader.read(sheet.name, cell.formula, cell)))
        volatile.push({ sheet: sheet.name, r: cell.r, c: cell.c });
  return volatile.length ? reach(model, volatile, graph, reader) : new Set<string>();
}

/** A cell's stored value as the engine computes one: a date its serial number. */
function storedValue(cell: CellModel, date1904: boolean): CellValue {
  return cell.value !== null && typeof cell.value === 'object' && 'date' in cell.value
    ? (calcValue(cell.value, date1904) as CellValue)
    : cell.value;
}

/** Whether a value computed (`asStored`) is the one stored: an empty text and an empty result read alike, and numbers one apart in the 15th digit (`withinLastDigit`). */
function reproduces(computed: CellValue, stored: CellValue): boolean {
  return (
    sameValue(computed, stored) ||
    (typeof computed === 'number' &&
      typeof stored === 'number' &&
      withinLastDigit(computed, stored)) ||
    ((computed === '' || computed === 0) && stored === '')
  );
}

/** A computed value as Excel would have stored it: an empty result is 0, an error its kind. */
function asStored(computed: unknown): CellValue {
  if (computed instanceof DetailedCellError) return { error: computed.value };
  if (computed === null || computed === undefined) return 0;
  return computed as CellValue;
}

/**
 * Calibration against Excel itself: the unchanged version is computed in
 * full, and each formula the changes feed there (and each the dependency
 * graph cannot see through) is held to the value Excel stored for it, to 15
 * significant digits. One with no stored value, an array formula, or one a
 * volatile function feeds (its stored value is of another moment) gets no
 * verdict, and today's rules. The instance is destroyed before the changed
 * model is built, so the two are never held at once.
 */
function calibrate(
  calibration: Calibration,
  changed: Pos[],
  /** compare the whole file even when no change is in it (`unseenChanges` found formulas to judge) */
  wholeFile = false,
): Verdicts | undefined {
  const original = calibration.model;
  if (!original.sheets.some((sheet) => cellList(sheet).some((cell) => cell.formula)))
    return undefined;
  const starts: Pos[] = [];
  for (const pos of changed) {
    const at = calibration.origin(pos.sheet, pos.r, pos.c);
    if (at) starts.push(at);
  }
  if (!starts.length && !wholeFile) return undefined;
  const hf = buildEngine(original);
  let healthy = false;
  try {
    const reader = new FormulaReader(original);
    const graph = graphOf(hf);
    const cone = starts.length ? reach(original, starts, graph, reader) : new Set<string>();
    // a volatile formula's stored value is of another moment, and so is what reads it; so may be
    // that of a formula whose reads are unknown
    const tainted = volatileFed(original, graph, reader);
    const verdicts: Verdicts = {
      reproduced: new Set(),
      failed: new Set(),
      diverged: new Map(),
      unjudged: new Set(),
    };
    for (const sheet of original.sheets) {
      const id = must(hf.getSheetId(sheet.name), `HyperFormula sheet for “${sheet.name}”`);
      for (const cell of cellList(sheet)) {
        if (!cell.formula || cell.array || cell.value === null || cell.value === undefined)
          continue;
        const key = positionKey(sheet.name, cell.r, cell.c);
        if (tainted.has(key)) {
          verdicts.unjudged.add(key);
          continue;
        }
        const computed = asStored(hf.getCellValue({ sheet: id, row: cell.r - 1, col: cell.c - 1 }));
        const same = reproduces(computed, storedValue(cell, !!original.date1904));
        if (!same) verdicts.diverged.set(key, modelValue(computed, cell));
        if (cone.has(key)) (same ? verdicts.reproduced : verdicts.failed).add(key);
      }
    }
    healthy = true;
    return verdicts;
  } finally {
    // the model is given to the same engine next, as an update of this version
    textLeft = null;
    releaseEngine(hf, healthy, true);
  }
}

/** HyperFormula holding the model, its names given; the text budget set for it. */
/**
 * The model as the engine is given it, and the formulas it cannot be given
 * exactly, by `positionKey`, to be marked: no formula whose meaning the
 * engine would take otherwise than Excel is given to it as it stands.
 * SUBTOTAL and AGGREGATE without the subtotals Excel skips in their ranges
 * (nested-subtotals.ts); 3-D references written out over their sheets
 * (three-d.ts).
 */
function givenToEngine(model: WorkbookModel): { model: WorkbookModel; unclear: Set<string> } {
  const subtotals = skippingNestedSubtotals(model);
  const threeD = expandingThreeD(subtotals.model);
  return {
    model: threeD.model,
    unclear: threeD.unclear.size
      ? new Set([...subtotals.unclear, ...threeD.unclear])
      : subtotals.unclear,
  };
}

/** How many calculation engines were built since the count was started: read by tests. */
export const engineBuilds = { count: 0 };

/**
 * The calculation engine holding the model: the one kept, updated where it
 * held the same sheets (a version calibrated against, then the model made
 * from it), else reloaded or built (kept-engine.ts). Release it with
 * `releaseEngine`.
 */
function buildEngine(written: WorkbookModel, edited?: readonly Pos[]): HyperFormula {
  engineBuilds.count++;
  const model = readableByHyperFormula(givenToEngine(written).model);
  countText();
  textLeft = { chars: TEXT_BUDGET - textHeld(model) };
  const quoted = new Map<string, string>();
  const extent = extentOf(model);
  const editedKeys = edited?.length
    ? new Set(edited.map((pos) => positionKey(pos.sheet, pos.r, pos.c)))
    : undefined;
  const sheets = model.sheets.map(
    (sheet) =>
      [sheet.name, sheetGrid(sheet, quoted, !!model.date1904, extent, editedKeys)] as const,
  );
  return engineHolding(`calc ${!!model.date1904}`, config(!!model.date1904), {
    sheets,
    namesKey: JSON.stringify(
      (model.names ?? []).map((name) => [name.name, name.scope ?? null, name.formula]),
    ),
    addNames: (hf) => addNames(hf, model),
  });
}

/**
 * What HyperFormula's dependency graph alone says `starts` feed in `model`,
 * by `positionKey`: what the test deciding GRAPH_COMPLETE asks
 * (graph-trust.test.ts).
 */
export function graphFeeds(model: WorkbookModel, starts: Pos[]): Set<string> {
  const hf = buildEngine(model);
  let healthy = false;
  try {
    const fed = fedBy(hf, starts);
    healthy = true;
    return fed;
  } finally {
    textLeft = null;
    releaseEngine(hf, healthy);
  }
}

/** The cells of `changed` and the formula cells they feed, directly or not, by `positionKey`. */
function fedBy(hf: HyperFormula, changed: Pos[]): Set<string> {
  const fed = new Set(changed.map((pos) => positionKey(pos.sheet, pos.r, pos.c)));
  const ranges = new Set<string>();
  const pending: Array<SimpleCellAddress | SimpleCellRange> = [];
  for (const pos of changed) {
    const sheet = hf.getSheetId(pos.sheet);
    if (sheet !== undefined) pending.push({ sheet, row: pos.r - 1, col: pos.c - 1 });
  }
  for (let next = pending.pop(); next; next = pending.pop()) {
    for (const dependent of hf.getCellDependents(next)) {
      if ('start' in dependent) {
        const { start, end } = dependent;
        const key = `${start.sheet}:${start.row}:${start.col}:${end.row}:${end.col}`;
        if (ranges.has(key)) continue;
        ranges.add(key);
      } else {
        // a defined name's own vertex: what uses the name is fed through what the name reads (reads.ts)
        if (dependent.sheet < 0) continue;
        const key = positionKey(
          hf.getSheetName(dependent.sheet) ?? '',
          dependent.row + 1,
          dependent.col + 1,
        );
        if (fed.has(key)) continue;
        fed.add(key);
      }
      pending.push(dependent);
    }
  }
  return fed;
}

/**
 * Nothing recalculated (beyond the budget, or the engine failed): every
 * formula the changes reach, and every cell an array of them fills, keeps
 * Excel's value, marked, so a value a change made out of date is never
 * written as current (the ninth review: one large range stopped the whole
 * workbook, and the edit's own C1 = A1*2 was written stale, unmarked). What
 * the changes reach is found by the reader alone, testing each changed cell
 * against the areas a formula reads: no range is expanded into its cells.
 */
function refused(model: Workbook, notice: string, given: Pos[] | undefined): RecalcResult {
  if (!given?.length) return { model, changed: 0, notice };
  const fed = reach(model, given);
  const stale: Pos[] = [];
  const out: Workbook = withSheets(model, []);
  for (const sheet of model.sheets) {
    const marked = new Set<string>();
    for (const cell of cellList(sheet)) {
      if (!cell.formula || !fed.has(positionKey(sheet.name, cell.r, cell.c))) continue;
      marked.add(cellKey(cell.r, cell.c));
      if (!cell.spill) continue;
      const range = parseRange(cell.spill);
      for (let r = range.r1; r <= range.r2; r++)
        for (let c = range.c1; c <= range.c2; c++) marked.add(cellKey(r, c));
    }
    if (!marked.size) {
      out.sheets.push(sheet);
      continue;
    }
    const cells = { ...sheet.cells };
    for (const key of marked) {
      const cell = cells[key];
      if (!cell) continue;
      cells[key] = { ...cell, stale: true };
      stale.push({ sheet: sheet.name, r: cell.r, c: cell.c });
    }
    out.sheets.push({ ...sheet, cells });
  }
  return stale.length ? { model: out, changed: 0, notice, stale } : { model, changed: 0, notice };
}

/**
 * The formulas no change feeds whose stored value is not what the engine
 * computes from the inputs they now read (realcheck r17, F9): a change the
 * changed cells do not show reached them. A merge laying the draft's edit of
 * a record on Main's moved copy of it (merge.ts `movesCarried`) compared
 * the result with Main so rewritten, and the edit read as Main's own: the
 * formulas it fed kept Main's values, unmarked (Consolidated!U210 =+T210-R210
 * stored 24 over 5825 - 6956). Each such formula is held to the version its
 * stored value came from (the calibration file at its place holding that
 * formula and that value): there the engine reproduced it, so it computes
 * it as Excel does and it is recalculated (`computed`); there it computed
 * the value it computes now, so its inputs are as they were and Excel's
 * value stands; otherwise (it computed another, or no version holds it) it
 * keeps Excel's value, marked (`marked`). An array formula, one with no
 * stored value, and one a volatile function feeds are left as before: their
 * stored values are of another moment, and Excel computes them on opening.
 * Where no version was compared (no changed cell is in any, as in that merge,
 * whose changed cells were none), every one found is marked, and the caller
 * compares each version whole and starts again (`recalcAttempt`).
 */
function unseenChanges(
  model: WorkbookModel,
  verdicts: Array<{ calibration: Calibration; found: Verdicts | undefined }>,
  isFed: (sheet: string, cell: CellModel) => boolean,
  computedOf: (sheet: SheetModel, cell: CellModel) => CellValue,
  volatile: () => Set<string>,
): { computed: string[]; marked: Pos[] } {
  const out: { computed: string[]; marked: Pos[] } = { computed: [], marked: [] };
  let tainted: Set<string> | undefined;
  for (const sheet of model.sheets)
    for (const cell of cellList(sheet)) {
      if (!cell.formula || cell.array || cell.value === null || cell.value === undefined) continue;
      if (isFed(sheet.name, cell)) continue;
      const now = computedOf(sheet, cell);
      const stored = storedValue(cell, !!model.date1904);
      if (reproduces(now, stored)) continue;
      const key = positionKey(sheet.name, cell.r, cell.c);
      tainted ??= volatile();
      if (tainted.has(key)) continue;
      let reproducedThere = false;
      let unchanged = false;
      for (const { calibration, found } of verdicts) {
        if (!found) continue;
        const at = calibration.origin(sheet.name, cell.r, cell.c, cell.formula);
        if (!at) continue;
        const there = calibration.model.sheets.find((one) => one.name === at.sheet)?.cells[
          cellKey(at.r, at.c)
        ];
        // the version this stored value came from
        if (!there || !sameValue(storedValue(there, !!calibration.model.date1904), stored))
          continue;
        const atKey = positionKey(at.sheet, at.r, at.c);
        if (found.unjudged.has(atKey)) continue;
        const computedThere = found.diverged.get(atKey);
        if (computedThere === undefined) reproducedThere = true;
        else if (sameValue(computedThere, now)) unchanged = true;
      }
      if (unchanged) continue;
      if (reproducedThere) out.computed.push(key);
      else out.marked.push({ sheet: sheet.name, r: cell.r, c: cell.c });
    }
  return out;
}

/**
 * Returns a new model with formula values recomputed. If the engine cannot
 * evaluate a function (#NAME?) the previous cached value is kept, and with
 * `options.changed` so is the value of every formula no change feeds; files we write
 * are also flagged so Excel recalculates fully on open. Beyond the formula
 * budget, or when the calculation engine fails, nothing is recalculated: a
 * notice says so, and what the changes reach is marked (`refused`).
 */
/** Why a formula starts a marking: what kept the engine from computing it. */
export type MarkReason =
  | 'unclear'
  | 'failed'
  | 'precision'
  | 'cannot-compute'
  | 'blank-by-position'
  | 'unsure-inputs'
  | 'date-text'
  | 'unseen';

/** One recalculation's marking, for probes: what a change fed, and where each marking started. */
export interface RecalcReport {
  fed: number | null;
  stale: Pos[];
  roots: Array<{ pos: Pos; reason: MarkReason; formula?: string }>;
  /** the formulas the given cells feed, by position key */
  reachOf: (starts: Pos[]) => Set<string>;
  /** each version calibrated against: the formulas, by position key there, whose stored value the engine does not reproduce */
  diverged: ReadonlyMap<string, CellValue>;
}

/**
 * A listener told of every recalculation's marking (E3: why cells come back
 * marked). Off unless a probe sets it; the reasons are worked out only then.
 */
export const recalcDiagnostics: { listener: ((report: RecalcReport) => void) | null } = {
  listener: null,
};

export function recalcModel(model: Workbook, options: RecalcOptions = {}): RecalcResult {
  // every version is read, and the result made of new records: each sheet's cells listed once
  return listingCells(() => recalcModelOnce(model, options));
}

function recalcModelOnce(model: Workbook, options: RecalcOptions): RecalcResult {
  const first = recalcAttempt(model, options, false);
  // formulas a change the changed cells do not show may feed, and no version was compared whole:
  // once more, each version compared whole (`unseenChanges`)
  return first === WHOLE_FILE ? (recalcAttempt(model, options, true) as RecalcResult) : first;
}

/** What `recalcAttempt` gives when it needs the versions calibrated against compared whole. */
const WHOLE_FILE = Symbol('compare each version whole');

function recalcAttempt(
  model: Workbook,
  options: RecalcOptions,
  wholeFile: boolean,
): RecalcResult | typeof WHOLE_FILE {
  const given = options.changed;
  // a workbook with no formula has nothing to recalculate: no engine is built, no work counted
  // (Track A, 17 December: a one-cell edit took 30–45 ms, most of it building the engine)
  if (!model.sheets.some((sheet) => cellList(sheet).some((cell) => cell.formula !== undefined)))
    return { model, changed: 0 };
  const calibrations = options.calibration ? [options.calibration].flat() : [];
  // each version calibrated against is evaluated once, and the model once more
  const notice = recalcNotice(model, 1 + (given?.length ? calibrations.length : 0));
  if (notice) return refused(model, notice, options.changed);
  let hf: HyperFormula | undefined;
  // whether the engine is left as it should be, and whether the same workbook is recalculated again at once
  let healthy = false;
  let again = false;
  try {
    // first, and alone: each unchanged version, calibrated, one engine at a time
    const verdicts =
      given?.length || wholeFile
        ? calibrations.map((calibration) => ({
            calibration,
            found: calibrate(calibration, given ?? [], wholeFile),
          }))
        : [];
    // what reading the file and calibrating left behind goes before the instance is built: the
    // build is the peak, and how much garbage it found held made it vary by 140 MB from run to run
    collectGarbage();
    // a held formula a version came with is given as its stored value, and marked (heldTaken)
    const heldGiven = new Set<string>();
    if (options.heldTaken?.length)
      for (const pos of options.heldTaken) {
        const sheet = model.sheets.find((one) => one.name === pos.sheet);
        const cell = sheet?.cells[`${pos.r}:${pos.c}`];
        if (sheet && cell && heldAsStored(cell, sheet.name))
          heldGiven.add(positionKey(pos.sheet, pos.r, pos.c));
      }
    hf = buildEngine(
      model,
      heldGiven.size
        ? given?.filter((pos) => !heldGiven.has(positionKey(pos.sheet, pos.r, pos.c)))
        : given,
    );
    let changed = 0;
    const stale: Pos[] = [];
    /** What calibration said of a formula: undefined when it gave no verdict. */
    // failed in any file that holds the formula is failed; reproduced in one and failed in none, reproduced
    const verdictOf = (sheet: string, cell: CellModel): keyof Verdicts | undefined => {
      if (!cell.formula) return undefined;
      let verdict: keyof Verdicts | undefined;
      for (const { calibration, found } of verdicts) {
        if (!found) continue;
        const at = calibration.origin(sheet, cell.r, cell.c, cell.formula);
        if (!at) continue;
        const key = positionKey(at.sheet, at.r, at.c);
        if (found.failed.has(key)) return 'failed';
        if (found.reproduced.has(key)) verdict = 'reproduced';
      }
      return verdict;
    };
    // worked out only when needed: what the changes feed, and every formula the dependency graph cannot see through
    const engine = must(hf, 'the calculation engine');
    const reader = new FormulaReader(model);
    const graph = graphOf(engine);
    let fed: Set<string> | undefined;
    /** formulas a change the changed cells do not show feeds, which the engine computes as Excel does */
    const unseenFed = new Set<string>();
    const isFed = (sheet: string, cell: CellModel): boolean => {
      if (!given) return true;
      if (unseenFed.size && unseenFed.has(positionKey(sheet, cell.r, cell.c))) return true;
      if (!given.length) return false;
      fed ??= reach(model, given, graph, reader);
      return fed.has(positionKey(sheet, cell.r, cell.c));
    };
    const valueOf = (sheet: SheetModel, cell: CellModel): unknown =>
      engine.getCellValue({
        sheet: must(engine.getSheetId(sheet.name), `HyperFormula sheet for “${sheet.name}”`),
        row: cell.r - 1,
        col: cell.c - 1,
      });
    // a formula's value as the engine computed it, as the model holds values
    const computedValue: ComputedValue = (sheet, cell) => {
      const value = valueOf(sheet, cell);
      if (value instanceof DetailedCellError) return { error: value.value };
      if (typeof value === 'number' || typeof value === 'string' || typeof value === 'boolean')
        return value;
      return value === null ? null : undefined;
    };
    // the changed formulas whose value spills into the cells beside
    const spilled: Pos[] = [];
    for (const pos of given ?? []) {
      const id = engine.getSheetId(pos.sheet);
      if (id === undefined) continue;
      if (engine.getCellType({ sheet: id, row: pos.r - 1, col: pos.c - 1 }) === 'ARRAYFORMULA')
        spilled.push(pos);
    }
    // the formulas a change may feed that the engine cannot compute, and the cells an array of them fills
    const blockedFrom: Pos[] = [];
    // a formula the engine could not be given exactly
    const { unclear } = givenToEngine(model);
    const sheetsByName = new Map(model.sheets.map((one) => [one.name.toLowerCase(), one]));
    // the rows each sheet hides, from the row settings read with the model (residue.ts)
    const hiddenBySheet = new Map<string, Set<number>>();
    const hiddenIn = (sheet: string): ReadonlySet<number> => {
      const told = options.hiddenRows?.get(sheet);
      if (told) return told;
      let rows = hiddenBySheet.get(sheet);
      if (!rows) {
        rows = new Set<number>();
        const name = model.sheets.find((one) => one.name.toLowerCase() === sheet)?.name;
        const settings = name === undefined ? undefined : model.residue?.sheets[name]?.rows;
        for (const [r, text] of Object.entries(settings ?? {}))
          if (/(?:^| )hidden=(?:1|true)(?: |$)/.test(text)) rows.add(Number(r));
        hiddenBySheet.set(sheet, rows);
      }
      return rows;
    };
    // a formula no change feeds keeps Excel's value only when that value is still what its inputs
    // give: where it is not, a change the changed cells do not show feeds it (unseenChanges)
    const unseen =
      given && calibrations.length
        ? unseenChanges(
            model,
            verdicts,
            isFed,
            (sheet, cell) => modelValue(valueOf(sheet, cell), cell),
            () => volatileFed(model, graph, reader),
          )
        : { computed: [], marked: [] };
    // no version was compared whole: compare them, and start again (unless that is past the budget,
    // when they keep Excel's values, marked)
    if (unseen.marked.length && !verdicts.some(({ found }) => found) && !wholeFile)
      if (!recalcNotice(model, 1 + calibrations.length)) {
        healthy = true;
        again = true;
        return WHOLE_FILE;
      }
    for (const key of unseen.computed) unseenFed.add(key);
    const listening = recalcDiagnostics.listener !== null;
    const roots: RecalcReport['roots'] = [];
    const root = (pos: Pos, reason: MarkReason, formula?: string) => {
      if (listening) roots.push({ pos, reason, ...(formula ? { formula } : {}) });
    };
    for (const sheet of model.sheets)
      for (const cell of cellList(sheet)) {
        if (!cell.formula || !isFed(sheet.name, cell)) continue;
        if (unclear.has(positionKey(sheet.name, cell.r, cell.c))) {
          blockedFrom.push({ sheet: sheet.name, r: cell.r, c: cell.c });
          root({ sheet: sheet.name, r: cell.r, c: cell.c }, 'unclear', cell.formula);
          continue;
        }
        const verdict = unseenFed.has(positionKey(sheet.name, cell.r, cell.c))
          ? 'reproduced'
          : verdictOf(sheet.name, cell);
        // each formula's reading is made here, once, and not kept: one per formula held to
        // the end cost 140 MB at the cell limit (bar case recalcXlsx-worst-workbook-cells)
        const reading = reader.read(sheet.name, cell.formula, cell);
        // the engine did not reproduce Excel's value from the unchanged inputs: it keeps Excel's
        // with precision as displayed Excel rounds what each cell shows first: the engine does not
        if (
          verdict !== 'failed' &&
          !model.precisionAsDisplayed &&
          !cannotCompute(valueOf(sheet, cell), cell, reading, verdict === 'reproduced') &&
          !blankByPosition(model, reading) &&
          !unsureInputs(
            cell.formula,
            sheet.name,
            reading,
            sheetsByName,
            hiddenIn,
            valueOf(sheet, cell),
            computedValue,
          )
        )
          continue;
        blockedFrom.push({ sheet: sheet.name, r: cell.r, c: cell.c });
        if (listening)
          root(
            { sheet: sheet.name, r: cell.r, c: cell.c },
            verdict === 'failed'
              ? 'failed'
              : model.precisionAsDisplayed
                ? 'precision'
                : cannotCompute(valueOf(sheet, cell), cell, reading, verdict === 'reproduced')
                  ? 'cannot-compute'
                  : blankByPosition(model, reading)
                    ? 'blank-by-position'
                    : 'unsure-inputs',
            cell.formula,
          );
        if (!cell.spill) continue;
        const range = parseRange(cell.spill);
        for (let r = range.r1; r <= range.r2; r++)
          for (let c = range.c1; c <= range.c2; c++)
            if (r !== cell.r || c !== cell.c) blockedFrom.push({ sheet: sheet.name, r, c });
      }
    // text a locale would read as a date, and what reads it a change feeds: the engine does not
    // guess the day and month order, so these keep Excel's value, marked; and text arithmetic may
    // read as a number otherwise than Excel (a number beside a no-break space)
    const dateText = [...localeDateText(model), ...unsureNumberText(model)];
    if (dateText.length) {
      const reached = reach(model, dateText, graph, reader);
      // only the formulas that make a number of the text, and what they feed (text-readers.ts)
      const readers =
        textConverters(model, dateText, reached, reader, (sheetName, cell) => {
          const sheet = sheetsByName.get(sheetName.toLowerCase());
          if (!sheet) return undefined;
          const value = valueOf(sheet, cell);
          return value instanceof DetailedCellError ? undefined : value;
        }) ?? reached;
      for (const sheet of model.sheets)
        for (const cell of cellList(sheet))
          if (
            cell.formula &&
            readers.has(positionKey(sheet.name, cell.r, cell.c)) &&
            isFed(sheet.name, cell)
          ) {
            blockedFrom.push({ sheet: sheet.name, r: cell.r, c: cell.c });
            root({ sheet: sheet.name, r: cell.r, c: cell.c }, 'date-text', cell.formula);
          }
    }
    blockedFrom.push(...unseen.marked);
    for (const pos of unseen.marked) root(pos, 'unseen');
    // what those feed is computed from values that may be out of date: it keeps Excel's, marked, too
    const blocked = blockedFrom.length
      ? reach(model, blockedFrom, graph, reader)
      : new Set<string>();
    const out: Workbook = withSheets(model, []);
    for (const sheet of model.sheets) {
      const cells = { ...sheet.cells };
      for (const key in sheet.cells) {
        const cell = sheet.cells[key];
        if (blocked.has(positionKey(sheet.name, cell.r, cell.c))) {
          // Excel's value is kept; marked, so it never looks current (a cell an array fills among them)
          cells[key] = { ...cell, stale: true };
          stale.push({ sheet: sheet.name, r: cell.r, c: cell.c });
          continue;
        }
        if (heldGiven.has(positionKey(sheet.name, cell.r, cell.c))) {
          cells[key] = { ...cell, stale: true };
          stale.push({ sheet: sheet.name, r: cell.r, c: cell.c });
          continue;
        }
        // a formula no change feeds keeps the value Excel stored
        if (!cell.formula || !isFed(sheet.name, cell)) continue;
        // a fed formula the engine cannot compute is blocked above (reach keeps the cells it
        // starts from), so every one left here is computed
        const value = modelValue(valueOf(sheet, cell), cell);
        // a date is the serial number the engine computes
        const stored =
          cell.value !== null && typeof cell.value === 'object' && 'date' in cell.value
            ? calcValue(cell.value, !!model.date1904)
            : cell.value;
        if (sameValue(value, stored as CellValue)) continue;
        changed++;
        cells[key] = { ...cell, value, text: formatValue(value, cell.numFmt) };
      }
      out.sheets.push({ ...sheet, cells });
    }
    healthy = true;
    recalcDiagnostics.listener?.({
      fed: fed?.size ?? null,
      stale,
      roots,
      reachOf: (starts) => reach(model, starts, graph, reader),
      diverged: new Map(verdicts.flatMap(({ found }) => (found ? [...found.diverged] : []))),
    });
    return {
      model: out,
      changed,
      ...(stale.length ? { stale } : {}),
      ...(spilled.length ? { spilled } : {}),
    };
  } catch (error) {
    const failed = error instanceof TooMuchText ? RECALC_TOO_MUCH_TEXT : RECALC_FAILED;
    return refused(model, failed, options.changed);
  } finally {
    textLeft = null;
    if (hf) releaseEngine(hf, healthy, again);
  }
}
