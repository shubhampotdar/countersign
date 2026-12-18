/**
 * Formulas the engine computes otherwise than Excel on some inputs only
 * (diff plan E4: the "wrong but unmarked" list of limitations.md). On the
 * inputs Excel saw, calibration vouches for a formula; on new ones these
 * differ without anything showing, so where the new inputs are of the kind
 * that differs, the formula keeps Excel's value, marked as not recalculated:
 *
 * - an approximate VLOOKUP, HLOOKUP, MATCH or LOOKUP whose searched line is
 *   not in strict order (Excel's search and the engine's stop at different
 *   cells), or is not a range written out;
 * - AND and OR given only references holding no logical value or number
 *   (Excel #VALUE!, the engine FALSE); PRODUCT given only references holding
 *   no number (Excel 0, the engine 1);
 * - REPLACE's start or count, or SUBSTITUTE's instance, a fraction or text,
 *   and SUBSTITUTE of an empty text;
 *   SUMPRODUCT given a range holding text or a logical value;
 * - an error as the criterion of COUNTIF, SUMIF, AVERAGEIF and their -IFS
 *   forms, and COUNTIF or COUNTIFS the engine computes to an error, which
 *   Excel's never is (a criterion calculated to an error: Excel counts the
 *   cells holding it);
 * - DAY, MONTH and YEAR of day 0 (an empty cell, or a number under 1);
 * - SUBTOTAL and AGGREGATE with a function or option that skips hidden rows
 *   (SUBTOTAL 101 to 111, AGGREGATE options 1, 3, 5 and 7), or one not
 *   written out, reading a row the file hides: the engine computes them as if
 *   every row showed (calibration sees it only where a hidden row's value
 *   already counted);
 * - INDEX of a range written out of several rows and columns given a row
 *   only (Excel: the whole row, an array; the engine: its first cell), or
 *   given a row or column from a cell that is empty or holds a number from 0
 *   to under 1 (Excel: the whole column or row; the engine #VALUE!, which
 *   IFERROR would hide). A fraction from 1 up is truncated, as Excel does
 *   (excel-rounding.ts `excelIndex`, coercion-table.test.ts).
 *
 * Each is read from the formula's own arguments and the cells they name
 * (`tests/engine/wrong-unmarked-closed.test.ts`).
 */
import { TEXT_ORDER } from './text-order';
import { lettersToCol } from './a1';
import { dateToSerial } from './values';
import { type CellModel, type CellValue, type SheetModel } from './types';

/** The index of the quote closing the string or quoted sheet name opened at `start` ("" or '' inside it). */
export function literalEnd(formula: string, start: number): number {
  const quote = formula[start];
  let i = start + 1;
  while (i < formula.length) {
    if (formula[i] === quote) {
      if (formula[i + 1] !== quote) return i;
      i += 2;
    } else i++;
  }
  return formula.length;
}

/** The arguments' texts of the call opened at `open`, and the index of its closing bracket. */
export function argumentsOf(formula: string, open: number): { texts: string[]; close: number } {
  const texts: string[] = [];
  let depth = 0;
  let from = open + 1;
  for (let i = open + 1; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") i = literalEnd(formula, i);
    else if (ch === '(' || ch === '{') depth++;
    else if ((ch === ')' || ch === '}') && depth > 0) depth--;
    else if (ch === ')') {
      texts.push(formula.slice(from, i));
      return { texts, close: i };
    } else if (ch === ',' && depth === 0) {
      texts.push(formula.slice(from, i));
      from = i + 1;
    }
  }
  return { texts, close: formula.length };
}

/** The functions this module reads the inputs of. */
export const UNSURE_FUNCTIONS = new Set([
  'VLOOKUP',
  'HLOOKUP',
  'MATCH',
  'LOOKUP',
  // AND and OR are not here: they read cells as Excel's do (excel-rounding.ts `logicalsOf`)
  'PRODUCT',
  'REPLACE',
  'SUBSTITUTE',
  'SUMPRODUCT',
  'COUNTIF',
  'COUNTIFS',
  'SUMIF',
  'SUMIFS',
  'AVERAGEIF',
  'AVERAGEIFS',
  'MAXIFS',
  'MINIFS',
  'DAY',
  'MONTH',
  'YEAR',
  'SUBTOTAL',
  'AGGREGATE',
  'INDEX',
]);

/** The most cells a searched line or a range is read through; a longer one is taken as unsure. */
const MOST_READ = 100_000;

/** Each call of these functions in a formula, outside strings: its name and its arguments' texts. */
function callsIn(formula: string): Array<{ name: string; args: string[] }> {
  const out: Array<{ name: string; args: string[] }> = [];
  const word = /[A-Za-z_][\w.]*/y;
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      i = literalEnd(formula, i);
      continue;
    }
    if (/[\w.$]/.test(formula[i - 1] ?? '')) continue;
    word.lastIndex = i;
    const match = word.exec(formula);
    if (!match) continue;
    const end = i + match[0].length;
    const name = match[0].toUpperCase().replace(/^_XLFN\./, '');
    if (formula[end] === '(' && UNSURE_FUNCTIONS.has(name))
      out.push({ name, args: argumentsOf(formula, end).texts.map((text) => text.trim()) });
    i = end - 1;
  }
  return out;
}

/** A range written out: an optional sheet, then a cell, a range of cells, or whole columns. */
const WRITTEN =
  /^(?:('(?:[^']|'')+'|[^\s!'"(),:]+)!)?(?:\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?|\$?([A-Z]{1,3}):\$?([A-Z]{1,3}))$/i;

/** The cells of a range written out, by row, clamped to the sheet's extent; undefined if not one, or too large. */
function areaOf(
  text: string,
  sheets: ReadonlyMap<string, SheetModel>,
  own: string,
): { sheet: SheetModel; r1: number; c1: number; r2: number; c2: number } | undefined {
  const match = WRITTEN.exec(text);
  if (!match) return undefined;
  const sheetName = match[1]
    ? match[1].replace(/^'|'$/g, '').replaceAll("''", "'").toLowerCase()
    : own.toLowerCase();
  const sheet = sheets.get(sheetName);
  if (!sheet) return undefined;
  const [r1, c1, r2, c2] = match[2]
    ? [
        Number(match[3]),
        lettersToCol(match[2].toUpperCase()),
        Number(match[5] ?? match[3]),
        lettersToCol((match[4] ?? match[2]).toUpperCase()),
      ]
    : [
        1,
        lettersToCol(match[6].toUpperCase()),
        sheet.rowCount,
        lettersToCol(match[7].toUpperCase()),
      ];
  const area = {
    sheet,
    r1: Math.min(r1, r2),
    c1: Math.min(c1, c2),
    r2: Math.min(Math.max(r1, r2), Math.max(sheet.rowCount, 1)),
    c2: Math.min(Math.max(c1, c2), Math.max(sheet.colCount, 1)),
  };
  if (area.r2 < area.r1 || area.c2 < area.c1) return { ...area, r2: area.r1 - 1 };
  if ((area.r2 - area.r1 + 1) * (area.c2 - area.c1 + 1) > MOST_READ) return undefined;
  return area;
}

/** A formula cell's value as the engine computed it now: undefined where it has none. */
export type ComputedValue = (sheet: SheetModel, cell: CellModel) => CellValue | undefined;

type Area = NonNullable<ReturnType<typeof areaOf>> & { computed?: ComputedValue };

/**
 * The values of an area's cells, row by row (null for an empty cell). A
 * formula's is the value the engine computed now, where it was given one: its
 * cached value is what it held before (none at all in a file written without
 * values, where an INDEX reading a period number in a formula read as given
 * an empty cell, and 538 formulas of a generated model were left without a
 * value; the round-18 clean-copy check).
 */
function valuesOf(area: Area): CellValue[] {
  const out: CellValue[] = [];
  for (let r = area.r1; r <= area.r2; r++)
    for (let c = area.c1; c <= area.c2; c++) {
      const cell: CellModel | undefined = area.sheet.cells[`${r}:${c}`];
      const value =
        cell?.formula && area.computed
          ? (area.computed(area.sheet, cell) ?? cell.value)
          : cell?.value;
      out.push(value === undefined || value === '' ? null : value);
    }
  return out;
}

const isErrorValue = (v: CellValue): boolean => typeof v === 'object' && v !== null && 'error' in v;
const isNumber = (v: CellValue): v is number => typeof v === 'number';

/** Where Excel's search order puts a value: numbers, then text (case aside), then logical values. */
function orderOf(v: CellValue): [number, number | string] | undefined {
  if (typeof v === 'number') return [0, v];
  if (typeof v === 'string') return [1, v.toLowerCase()];
  if (typeof v === 'boolean') return [2, v ? 1 : 0];
  // a date is the number it stands for, in order with the numbers, as Excel stores and searches it
  // (the eighteenth review, should 9); the epoch does not change the order
  if (typeof v === 'object' && v !== null && 'date' in v) {
    const serial = dateToSerial(new Date(v.date), false);
    return Number.isFinite(serial) ? [0, serial] : undefined;
  }
  return undefined;
}

/**
 * Whether a searched line is in strict order (ascending, or descending for
 * MATCH -1): empty cells after the last value aside, none between values,
 * no error and no value twice.
 */
function inStrictOrder(values: CellValue[], descending: boolean): boolean {
  let end = values.length;
  while (end > 0 && values[end - 1] === null) end--;
  let last: [number, number | string] | undefined;
  for (let i = 0; i < end; i++) {
    const key = orderOf(values[i]);
    if (!key) return false;
    if (last) {
      // text in Excel's order, case aside and accents counted, as the engine's sorted search reads it
      const cmp =
        key[0] !== last[0]
          ? key[0] - last[0]
          : typeof key[1] === 'string' && typeof last[1] === 'string'
            ? TEXT_ORDER.compare(key[1], last[1])
            : key[1] < last[1]
              ? -1
              : key[1] > last[1]
                ? 1
                : 0;
      if (cmp === 0 || (descending ? cmp > 0 : cmp < 0)) return false;
    }
    last = key;
  }
  return true;
}

/** A literal number written out, or undefined. */
function literalNumber(text: string): number | undefined {
  return /^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(text) ? Number(text) : undefined;
}

/** An argument's text upper-cased, or undefined when it is not given. */
function flag(text: string | undefined): string | undefined {
  return text === undefined ? undefined : text.toUpperCase();
}

/** Whether an approximate lookup's search is unsure: its line not written out, or not in strict order. */
function lookupUnsure(
  name: string,
  args: string[],
  at: (text: string) => Area | undefined,
): boolean {
  let line: Area | undefined;
  let descending = false;
  if (name === 'VLOOKUP' || name === 'HLOOKUP') {
    const exact = flag(args[3]);
    if (exact === 'FALSE' || exact === '0' || exact === 'FALSE()') return false;
    if (
      exact !== undefined &&
      exact !== '' &&
      exact !== 'TRUE' &&
      exact !== '1' &&
      exact !== 'TRUE()'
    )
      return true;
    const table = at(args[1] ?? '');
    if (!table) return true;
    line = name === 'VLOOKUP' ? { ...table, c2: table.c1 } : { ...table, r2: table.r1 };
  } else if (name === 'MATCH') {
    const type = flag(args[2]);
    if (type === '0') return false;
    if (type === '-1') descending = true;
    else if (type !== undefined && type !== '' && type !== '1') return true;
    line = at(args[1] ?? '');
    if (!line) return true;
    if (line.r1 !== line.r2 && line.c1 !== line.c2) return true;
  } else {
    // LOOKUP: the vector form searches its second argument; the array form, the first column or row
    line = at(args[1] ?? '');
    if (!line) return true;
    if (args.length < 3 && line.r1 !== line.r2 && line.c1 !== line.c2)
      line =
        line.c2 - line.c1 > line.r2 - line.r1 ? { ...line, r2: line.r1 } : { ...line, c2: line.c1 };
  }
  return !inStrictOrder(valuesOf(line), descending);
}

/** The values of every argument, when each is a range written out; undefined when any is something else. */
function onlyReferences(
  args: string[],
  at: (text: string) => Area | undefined,
): CellValue[] | undefined {
  const out: CellValue[] = [];
  for (const text of args) {
    const area = at(text);
    if (!area) return undefined;
    out.push(...valuesOf(area));
  }
  return out;
}

/** Whether an argument is, or names a cell holding, a fraction or text. */
function fractionOrText(text: string | undefined, at: (text: string) => Area | undefined): boolean {
  if (text === undefined || text === '') return false;
  const n = literalNumber(text);
  if (n !== undefined) return !Number.isInteger(n);
  if (/^".*"$/.test(text)) return true;
  const area = at(text);
  if (!area) return false;
  return valuesOf(area).some((v) => typeof v === 'string' || (isNumber(v) && !Number.isInteger(v)));
}

/** Whether one call reads inputs on which the engine and Excel differ. */
function callUnsure(
  call: { name: string; args: string[] },
  at: (text: string) => Area | undefined,
  readsHidden: boolean,
): boolean {
  const { name, args } = call;
  switch (name) {
    case 'VLOOKUP':
    case 'HLOOKUP':
    case 'MATCH':
    case 'LOOKUP':
      return lookupUnsure(name, args, at);
    case 'PRODUCT': {
      const values = onlyReferences(args, at);
      return !!values && !values.some(isNumber);
    }
    case 'REPLACE':
      return fractionOrText(args[1], at) || fractionOrText(args[2], at);
    case 'SUBSTITUTE': {
      // an empty text to replace: Excel gives the text as it is
      const old = args[1] ?? '';
      const oldArea = at(old);
      if (old === '""' || (oldArea && valuesOf(oldArea).some((v) => v === null))) return true;
      return fractionOrText(args[3], at);
    }
    case 'SUMPRODUCT':
      return args.some((text) => {
        const area = at(text);
        return (
          !!area && valuesOf(area).some((v) => typeof v === 'string' || typeof v === 'boolean')
        );
      });
    case 'COUNTIF':
    case 'SUMIF':
    case 'AVERAGEIF':
    case 'COUNTIFS':
    case 'SUMIFS':
    case 'AVERAGEIFS':
    case 'MAXIFS':
    case 'MINIFS': {
      // the criteria: the second argument of the -IF forms and COUNTIFS's even ones, the odd ones past the first of the rest
      const first =
        name === 'COUNTIF' || name === 'SUMIF' || name === 'AVERAGEIF' || name === 'COUNTIFS'
          ? 1
          : 2;
      const step = name.endsWith('S') ? 2 : Number.POSITIVE_INFINITY;
      for (let i = first; i < args.length; i += step) {
        const text = args[i];
        if (text.startsWith('#')) return true;
        const area = at(text);
        if (area && valuesOf(area).some(isErrorValue)) return true;
        if (!Number.isFinite(step)) break;
      }
      return false;
    }
    case 'DAY':
    case 'MONTH':
    case 'YEAR': {
      const text = args[0] ?? '';
      const n = literalNumber(text);
      if (n !== undefined) return n >= 0 && n < 1;
      const area = at(text);
      return !!area && valuesOf(area).some((v) => v === null || (isNumber(v) && v >= 0 && v < 1));
    }
    case 'SUBTOTAL': {
      const n = literalNumber(args[0] ?? '');
      return readsHidden && (n === undefined || n >= 100);
    }
    case 'INDEX': {
      if (args.length === 2) {
        const range = at(args[0] ?? '');
        if (range && range.r2 > range.r1 && range.c2 > range.c1) return true;
      }
      return args.slice(1, 3).some((text) => {
        const area = at(text);
        return (
          !!area &&
          valuesOf(area).some((v) => v === null || v === false || (isNumber(v) && v >= 0 && v < 1))
        );
      });
    }
    case 'AGGREGATE': {
      const option = literalNumber(args[1] ?? '');
      return readsHidden && (option === undefined || [1, 3, 5, 7].includes(option));
    }
    default:
      return false;
  }
}

/**
 * Whether a formula on sheet `own` calls one of these functions on inputs,
 * as the workbook holds them now, on which the engine and Excel differ.
 */
export function unsureOnInputs(
  formula: string,
  own: string,
  sheets: ReadonlyMap<string, SheetModel>,
  /** whether the formula reads a row the file hides */
  readsHidden: boolean,
  /** a formula's value as the engine computed it; its cached value when not given */
  computed?: ComputedValue,
): boolean {
  const calls = callsIn(formula);
  if (!calls.length) return false;
  const at = (text: string): Area | undefined => {
    const area = areaOf(text, sheets, own);
    return area && computed ? { ...area, computed } : area;
  };
  return calls.some((call) => callUnsure(call, at, readsHidden));
}
