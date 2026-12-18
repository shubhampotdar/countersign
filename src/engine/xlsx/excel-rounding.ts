/**
 * Rounding as Excel does it. Excel holds a number to 15 significant digits
 * for this: ROUND(1.005,2) rounds 1.00500000000000 and gives 1.01, where
 * rounding the double (1.00499999999999989…) gives 1. HyperFormula rounds the
 * double, so its ROUND, ROUNDUP, ROUNDDOWN, TRUNC, INT, MOD, FLOOR and CEILING
 * are replaced (INT(0.29*100) is 29 in Excel, MOD(0.3,0.1) is 0)
 * here, once, for every workbook the engine recalculates (it is the only user
 * of HyperFormula in this program).
 */
import {
  CellError,
  EmptyValue,
  ErrorType,
  FunctionArgumentType,
  FunctionPlugin,
  HyperFormula,
  type SimpleRangeValue,
} from 'hyperformula';
import type { ImplementedFunctions } from 'hyperformula';
import SSF from 'ssf';
import { sameTypeOrder, TEXT_ORDER, typeOrder } from './text-order';

/** A number at the 15 significant digits Excel keeps of it. */
export function excelDigits(value: number): number {
  return Number.isFinite(value) && value !== 0 ? Number(value.toPrecision(15)) : value;
}

type Mode = 'nearest' | 'up' | 'down';

const WHOLE: Record<Mode, (x: number) => number> = {
  nearest: Math.round,
  up: Math.ceil,
  down: Math.floor,
};

/**
 * `value` rounded to `places` decimal places (left of the point when
 * negative), away from zero (`up`), toward it (`down`) or to the nearest, a
 * half away from zero, all on its 15 significant digits.
 */
export function excelRound(value: number, places: number, mode: Mode): number {
  if (!Number.isFinite(value) || !Number.isFinite(places) || value === 0) return value;
  const digits = Math.max(-308, Math.min(308, Math.trunc(places)));
  const size = Math.abs(excelDigits(value));
  // places past the 15 digits the number holds leave nothing to round
  if (digits > 14 - Math.floor(Math.log10(size))) return value;
  const scale = 10 ** Math.abs(digits);
  const whole = WHOLE[mode](excelDigits(digits >= 0 ? size * scale : size / scale));
  const result = digits >= 0 ? whole / scale : whole * scale;
  return value < 0 ? -result : result;
}

/** FLOOR and CEILING: `value` to a multiple of `significance`, the quotient taken at 15 digits. */
function toMultiple(value: number, significance: number, up: boolean): number | CellError {
  if (value === 0) return 0;
  // CEILING to a multiple of 0 is 0 in Excel; FLOOR's is #DIV/0!
  if (significance === 0) return up ? 0 : new CellError(ErrorType.DIV_BY_ZERO);
  if (value > 0 && significance < 0) return new CellError(ErrorType.NUM);
  const quotient = excelDigits(value / significance);
  return excelDigits((up ? Math.ceil(quotient) : Math.floor(quotient)) * significance);
}

const NUMBER = { argumentType: FunctionArgumentType.NUMBER };
const SCALAR = { argumentType: FunctionArgumentType.SCALAR };
const STRING = { argumentType: FunctionArgumentType.STRING };

/**
 * TEXT as Excel formats: by the number format code, day and month names,
 * percentages, thousands separators and all (HyperFormula reads only a few
 * date codes). A number, or text that reads as one, is formatted; other text
 * goes through the format's text section.
 */
function excelText(value: unknown, format: string, date1904: boolean): string | CellError {
  // codes SSF formats otherwise than Excel are not computed here (#ERROR! is what the engine
  // keeps Excel's value for, marked): a lower-case a/p (Excel shows a lower-case letter) and a
  // lone s with fractions (SSF writes the fraction twice)
  const codes = format.replace(/"[^"]*"/g, '');
  if (/a\/p/.test(codes) || /(^|[^s])s\.0/i.test(codes)) return new CellError(ErrorType.ERROR);
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  const number =
    typeof value === 'number'
      ? value
      : typeof value === 'string' && value.trim() !== '' && Number.isFinite(Number(value))
        ? Number(value)
        : undefined;
  try {
    return SSF.format(format, number ?? (value as string), { date1904 });
  } catch {
    return new CellError(ErrorType.VALUE);
  }
}
const PLACES = { argumentType: FunctionArgumentType.NUMBER, defaultValue: 0 };
const OPTIONAL = { argumentType: FunctionArgumentType.NUMBER, defaultValue: 0 };

/**
 * `base` to the power `n`, as Excel's financial functions take it: a whole
 * number of periods by repeated squaring, which gives Excel's last digits
 * where Math.pow differs from them by one unit; any other power by Math.pow.
 */
function periodsPower(base: number, n: number): number {
  if (!Number.isInteger(n) || Math.abs(n) > 2 ** 31) return Math.pow(base, n);
  let result = 1;
  let square = base;
  for (let k = Math.abs(n); k > 0; k = Math.floor(k / 2)) {
    if (k % 2) result *= square;
    square *= square;
  }
  return n < 0 ? 1 / result : result;
}

/**
 * FV as Excel evaluates it, to the last bit on every FV case Excel stored in
 * the real files (POI's FinanceLibTests, 17 formulas): the power by
 * `periodsPower`, then -(present * term + payment * (1 + rate * type) / rate
 * * (term - 1)). The two terms can be large and of opposite sign (a loan paid
 * off at a high rate), so the order shows: HyperFormula's differs from Excel's
 * in the tenth digit on FinanceLibTests!H20 and in the fifteenth on H7 and H8.
 */
export function excelFv(
  rate: number,
  periods: number,
  payment: number,
  present: number,
  type: number,
): number {
  if (rate === 0) return -present - payment * periods;
  const term = periodsPower(1 + rate, periods);
  return -(present * term + ((payment * (1 + rate * (type ? 1 : 0))) / rate) * (term - 1));
}

/**
 * INDEX(range, row, column) as Excel gives it (realcheck r17, F11): a
 * fraction truncated (INDEX(A:A,97.7) is A97; HyperFormula read past the
 * row and gave the range's first cell); a range of one row given one index
 * takes it as the column, as Excel's page says; past the range #REF!, as it
 * says (HyperFormula #NUM!). A row or column of 0 (a whole column or row)
 * stays HyperFormula's #VALUE!, which keeps Excel's value, marked
 * (recalc.ts `wholeLine` reads the written-out case).
 */
export function excelIndex(
  range: SimpleRangeValue,
  rowGiven: number,
  columnGiven?: number,
): unknown {
  let row = Math.trunc(rowGiven);
  let column = columnGiven === undefined ? 1 : Math.trunc(columnGiven);
  if (columnGiven === undefined && range.height() === 1 && range.width() > 1)
    [row, column] = [1, row];
  if (row < 1 || column < 1) return new CellError(ErrorType.VALUE);
  if (row > range.height() || column > range.width()) return new CellError(ErrorType.REF);
  return range.data[row - 1][column - 1];
}

type Ast = { args: unknown[] };

/** The kinds of argument that name cells: their text and blanks are left out of AND, OR and XOR. */
const NAMES_CELLS = new Set([
  'CELL_REFERENCE',
  'CELL_RANGE',
  'COLUMN_RANGE',
  'ROW_RANGE',
  'NAMED_EXPRESSION',
]);

/** Functions whose result is a reference to cells, in Excel: their text and blanks are left out too. */
const GIVES_REFERENCE = new Set(['INDEX', 'OFFSET', 'INDIRECT', 'XLOOKUP']);

/**
 * Functions that give one of their arguments as it is (a reference stays a
 * reference, in Excel), with the place of the first argument that may be
 * given: IF(test, a, b), IFERROR(a, b), CHOOSE(n, a, b, …).
 */
const PASSES_ARGUMENT = new Map([
  ['IF', 1],
  ['IFERROR', 0],
  ['IFNA', 0],
  ['CHOOSE', 1],
]);

/**
 * Whether an argument names cells, as Excel reads it in AND, OR and XOR: a
 * reference, a range or a name; one in brackets, (B1); a function that gives
 * a reference (INDEX, OFFSET, INDIRECT, XLOOKUP); or IF, IFERROR, IFNA or
 * CHOOSE where every argument it may give names cells. HyperFormula reads
 * INDEX(…) and IF(…, B1) as values, so text there gave #VALUE! where Excel
 * leaves it out (the twenty-second review, minor 2).
 */
function namesCells(arg: unknown): boolean {
  const node = arg as {
    type?: string;
    expression?: unknown;
    procedureName?: string;
    args?: unknown[];
  };
  if (NAMES_CELLS.has(node.type ?? '')) return true;
  if (node.type === 'PARENTHESES') return namesCells(node.expression);
  if (node.type !== 'FUNCTION_CALL' || !node.procedureName) return false;
  const name = node.procedureName.toUpperCase();
  if (GIVES_REFERENCE.has(name)) return true;
  const from = PASSES_ARGUMENT.get(name);
  const given = from === undefined ? [] : (node.args ?? []).slice(from);
  return given.length > 0 && given.every((one) => namesCells(one));
}

/** A value as a number, where HyperFormula holds a date or a currency as an object. */
const numberOf = (value: unknown): number | undefined =>
  typeof value === 'number'
    ? value
    : value instanceof Object && typeof (value as { val?: unknown }).val === 'number'
      ? (value as { val: number }).val
      : undefined;

/**
 * The logical values AND, OR and XOR read from their arguments, as Excel
 * reads them: from cells (a reference, a range, a name, an array), a number
 * is TRUE unless 0 and a logical is itself, while text and blanks are left out;
 * a value given directly may also be the text TRUE or FALSE, and other text is
 * #VALUE!. An error is the result. HyperFormula read a blank or a text cell as
 * FALSE, so AND(2, a blank cell) was FALSE where Excel's is TRUE (the round-18
 * census, FormulaEvalTestData D136). With nothing to read, #VALUE!.
 */
function logicalsOf(evaluate: (ast: unknown) => unknown, args: unknown[]): boolean[] | CellError {
  const out: boolean[] = [];
  for (const arg of args) {
    const value = evaluate(arg);
    if (value instanceof CellError) return value;
    const fromCells = namesCells(arg);
    const values =
      value instanceof Object && 'valuesFromTopLeftCorner' in value
        ? [...(value as SimpleRangeValue).valuesFromTopLeftCorner()]
        : undefined;
    for (const one of values ?? [value]) {
      if (one instanceof CellError) return one;
      if (typeof one === 'boolean') out.push(one);
      else if (numberOf(one) !== undefined) out.push(numberOf(one) !== 0);
      else if (values || fromCells || one === EmptyValue) continue;
      else if (typeof one === 'string' && /^(?:true|false)$/i.test(one))
        out.push(one.toUpperCase() === 'TRUE');
      else return new CellError(ErrorType.VALUE);
    }
  }
  return out.length ? out : new CellError(ErrorType.VALUE);
}
type Run = (
  args: unknown,
  state: unknown,
  metadata: unknown,
  fn: (...args: number[]) => unknown,
) => unknown;

class ExcelRounding extends FunctionPlugin {
  static override implementedFunctions: ImplementedFunctions = {
    ROUND: { method: 'round', parameters: [NUMBER, PLACES] },
    ROUNDUP: { method: 'roundup', parameters: [NUMBER, PLACES] },
    ROUNDDOWN: { method: 'rounddown', parameters: [NUMBER, PLACES] },
    FLOOR: { method: 'floor', parameters: [NUMBER, NUMBER] },
    CEILING: { method: 'ceiling', parameters: [NUMBER, NUMBER] },
    TRUNC: { method: 'trunc', parameters: [NUMBER, PLACES] },
    INT: { method: 'int', parameters: [NUMBER] },
    MOD: { method: 'mod', parameters: [NUMBER, NUMBER] },
    TEXT: { method: 'text', parameters: [SCALAR, STRING] },
    FV: { method: 'fv', parameters: [NUMBER, NUMBER, NUMBER, OPTIONAL, OPTIONAL] },
    AND: {
      method: 'and',
      parameters: [{ argumentType: FunctionArgumentType.ANY }],
      repeatLastArgs: 1,
    },
    OR: {
      method: 'or',
      parameters: [{ argumentType: FunctionArgumentType.ANY }],
      repeatLastArgs: 1,
    },
    XOR: {
      method: 'xor',
      parameters: [{ argumentType: FunctionArgumentType.ANY }],
      repeatLastArgs: 1,
    },
    INDEX: {
      method: 'index',
      parameters: [
        { argumentType: FunctionArgumentType.RANGE },
        NUMBER,
        { argumentType: FunctionArgumentType.NUMBER, optionalArg: true },
      ],
    },
  };

  private call(name: string, ast: Ast, state: unknown, fn: (...args: number[]) => unknown) {
    return (this.runFunction as unknown as Run)(ast.args, state, this.metadata(name), fn);
  }

  private logicals(ast: Ast, state: unknown): boolean[] | CellError {
    return logicalsOf((arg) => this.evaluateAst(arg as never, state as never), ast.args);
  }

  and(ast: Ast, state: unknown) {
    const values = this.logicals(ast, state);
    return values instanceof CellError ? values : values.every(Boolean);
  }

  or(ast: Ast, state: unknown) {
    const values = this.logicals(ast, state);
    return values instanceof CellError ? values : values.some(Boolean);
  }

  xor(ast: Ast, state: unknown) {
    const values = this.logicals(ast, state);
    return values instanceof CellError ? values : values.filter(Boolean).length % 2 === 1;
  }

  round(ast: Ast, state: unknown) {
    return this.call('ROUND', ast, state, (n, p) => excelRound(n, p, 'nearest'));
  }

  roundup(ast: Ast, state: unknown) {
    return this.call('ROUNDUP', ast, state, (n, p) => excelRound(n, p, 'up'));
  }

  rounddown(ast: Ast, state: unknown) {
    return this.call('ROUNDDOWN', ast, state, (n, p) => excelRound(n, p, 'down'));
  }

  floor(ast: Ast, state: unknown) {
    return this.call('FLOOR', ast, state, (n, s) => toMultiple(n, s, false));
  }

  trunc(ast: Ast, state: unknown) {
    return this.call('TRUNC', ast, state, (n, p) => excelRound(n, p, 'down'));
  }

  int(ast: Ast, state: unknown) {
    return this.call('INT', ast, state, (n) => Math.floor(excelDigits(n)));
  }

  mod(ast: Ast, state: unknown) {
    return this.call('MOD', ast, state, (n, d) => {
      if (d === 0) return new CellError(ErrorType.DIV_BY_ZERO);
      // the remainder takes the divisor's sign, from the quotient as Excel holds it; when the
      // dividend and the multiple it subtracts are the same at Excel's 15 digits, it is 0
      const multiple = d * Math.floor(excelDigits(n / d));
      if (excelDigits(n) === excelDigits(multiple)) return 0;
      return excelDigits(n - multiple);
    });
  }

  text(ast: Ast, state: unknown) {
    return this.call('TEXT', ast, state, ((value: unknown, format: string) =>
      excelText(value, format, this.config.nullDate.year === 1904)) as unknown as (
      ...args: number[]
    ) => unknown);
  }

  fv(ast: Ast, state: unknown) {
    return this.call('FV', ast, state, excelFv);
  }

  index(ast: Ast, state: unknown) {
    return this.call('INDEX', ast, state, ((
      range: SimpleRangeValue,
      row: number,
      column?: number,
    ) => excelIndex(range, row, column)) as unknown as (...args: number[]) => unknown);
  }

  ceiling(ast: Ast, state: unknown) {
    return this.call('CEILING', ast, state, (n, s) => toMultiple(n, s, true));
  }
}

let registered = false;

/** HyperFormula's evaluator, a private member: its name, read through an index. */
const EXPORTER = '_exporter';
const EVALUATOR = '_evaluator';

/** The power of ten at or below `magnitude` (> 0), exactly: Math.log10 rounds 15 nines up to 15. */
export function exponentOf(magnitude: number): number {
  let exponent = Math.floor(Math.log10(magnitude));
  if (10 ** exponent > magnitude) exponent--;
  else if (10 ** (exponent + 1) <= magnitude) exponent++;
  return exponent;
}

/**
 * HyperFormula rounds each value it gives out to `precisionRounding` places
 * past its first digit (15 significant digits, as Excel keeps), finding the
 * first digit with Math.log10, which rounds 999,999,999,999,999 (and
 * 9,999,999,999.99999) up to the next power of ten: the value was given out
 * as 1,000,000,000,000,000 (review 8, item 12). The exporter's method is
 * replaced on its prototype, reached through a workbook built for the
 * purpose, with the exponent found exactly.
 */
function fifteenDigitsAtAnyMagnitude(): void {
  const probe = HyperFormula.buildEmpty({ licenseKey: 'gpl-v3' });
  try {
    const exporter = (probe as unknown as Record<string, object | undefined>)[EXPORTER];
    if (!exporter) throw new Error('HyperFormula changed: no exporter');
    const proto = Object.getPrototypeOf(exporter) as Record<string, unknown>;
    if (typeof proto.cellValueRounding !== 'function')
      throw new Error('HyperFormula changed: no cellValueRounding');
    proto.cellValueRounding = function (
      this: { config: { precisionRounding: number } },
      value: number,
    ): number {
      if (value === 0 || !Number.isFinite(value)) return value;
      const places = 10 ** (this.config.precisionRounding - exponentOf(Math.abs(value)));
      return value < 0
        ? -Math.round(-value * places) / places
        : Math.round(value * places) / places;
    };
  } finally {
    probe.destroy();
  }
}

/**
 * In Excel, empty text is not a number: `=""+1`, ABS("") and a sum of cells
 * one of which a formula left empty with "" are #VALUE!. HyperFormula reads
 * "" as 0. Its coercion is not configurable, so the one method is replaced
 * on the prototype, reached through a workbook built for the purpose; the
 * pins test checks it is still there.
 */
function emptyTextIsNoNumber(): void {
  const probe = HyperFormula.buildEmpty({ licenseKey: 'gpl-v3' });
  try {
    const internals = probe as unknown as Record<
      string,
      { interpreter: { arithmeticHelper: object } } | undefined
    >;
    const helper = internals[EVALUATOR]?.interpreter.arithmeticHelper;
    if (!helper) throw new Error('HyperFormula changed: no evaluator');
    const proto = Object.getPrototypeOf(helper) as Record<string, (arg: unknown) => unknown>;
    const original = proto.coerceNonDateScalarToMaybeNumber;
    if (typeof original !== 'function')
      throw new Error('HyperFormula changed: no coerceNonDateScalarToMaybeNumber');
    proto.coerceNonDateScalarToMaybeNumber = function (this: unknown, arg: unknown) {
      return arg === '' ? undefined : original.call(this, arg);
    };
  } finally {
    probe.destroy();
  }
}

/** A value's place in Excel's order of types (a number, a text, a logical); undefined for others. */
function typeRank(value: unknown): number | undefined {
  if (typeof value === 'number') return 1;
  if (
    value instanceof Object &&
    !(value instanceof CellError) &&
    typeof (value as { val?: unknown }).val === 'number'
  )
    return 1;
  if (typeof value === 'string') return 2;
  if (typeof value === 'boolean') return 3;
  return undefined;
}

/**
 * In Excel a comparison never reads text as a number: any number ranks below
 * any text, a logical above both, and two texts compare as text
 * (`"09:00">0.4` is TRUE, `"2024-03-10"="2024-3-10"` FALSE). HyperFormula's
 * compare first parses text with the date and time formats, and on two
 * numbers compares those (the twenty-first review, must 1: "09:00"<B2 gave
 * "late", unmarked). The method is replaced on the prototype, reached through
 * a workbook built for the purpose: text against a number or a logical ranks
 * by its type, two texts by the original's text comparison, and everything
 * else (blanks, two numbers, two logicals) as before. SWITCH and the
 * comparison operators go through it; COUNTIF's criteria, which Excel does
 * read as numbers, do not.
 */
function textComparesAsText(): void {
  const probe = HyperFormula.buildEmpty({ licenseKey: 'gpl-v3' });
  try {
    const internals = probe as unknown as Record<
      string,
      { interpreter: { arithmeticHelper: object } } | undefined
    >;
    const helper = internals[EVALUATOR]?.interpreter.arithmeticHelper;
    if (!helper) throw new Error('HyperFormula changed: no evaluator');
    type Compare = (
      this: { stringCmp(a: string, b: string): number },
      a: unknown,
      b: unknown,
    ) => number;
    const proto = Object.getPrototypeOf(helper) as Record<string, Compare>;
    const original = proto.compare;
    if (typeof original !== 'function' || typeof proto.stringCmp !== 'function')
      throw new Error('HyperFormula changed: no compare');
    proto.compare = function (left: unknown, right: unknown): number {
      if (typeof left === 'string' && typeof right === 'string') return this.stringCmp(left, right);
      if (typeof left === 'string' || typeof right === 'string') {
        const [a, b] = [typeRank(left), typeRank(right)];
        if (a !== undefined && b !== undefined) return Math.sign(a - b);
      }
      return original.call(this, left, right);
    };
  } finally {
    probe.destroy();
  }
}

/**
 * SHEET gives a sheet's place among the workbook's sheets (1 for the first);
 * HyperFormula gives its internal id, plus 1, which grows each time a kept
 * engine takes a workbook anew (kept-engine.ts reload): the same formula gave
 * 1419 after an edit and 182 in a full recalculation (graph-trust.test.ts).
 * The method is wrapped on the prototype: a number it gives is read as an id,
 * and given as that sheet's place, the ids being in the sheets' order.
 */
function sheetPlaces(): void {
  type Sheet = (this: SheetPluginThis, ...args: unknown[]) => unknown;
  const plugin = HyperFormula.getFunctionPlugin('SHEET')?.prototype as
    Record<string, Sheet> | undefined;
  const original = plugin?.['sheet'];
  if (!plugin || typeof original !== 'function') throw new Error('HyperFormula changed: no SHEET');
  plugin['sheet'] = function (this: SheetPluginThis, ...args: unknown[]) {
    const id = original.apply(this, args);
    if (typeof id !== 'number') return id;
    const mapping = this.dependencyGraph.sheetMapping;
    const ids = mapping
      .getSheetNames()
      .map((name) => mapping.getSheetId(name))
      .filter((one): one is number => typeof one === 'number')
      .toSorted((a, b) => a - b);
    const place = ids.indexOf(id - 1);
    return place < 0 ? id : place + 1;
  };
}

interface SheetPluginThis {
  dependencyGraph: {
    sheetMapping: { getSheetNames(): string[]; getSheetId(name: string): number | undefined };
  };
}

/** A lookup's option bag, as HyperFormula's search strategies take it. */
interface SearchOptions {
  ordering?: string;
  ifNoMatch?: string;
  returnOccurrence?: string;
}

/** A value as a lookup compares it: a number boxed with its format unboxed, text by its lower case. */
function lookupKey(value: unknown): unknown {
  const raw =
    value instanceof Object && !(value instanceof CellError) && 'val' in value
      ? (value as { val: unknown }).val
      : value;
  return typeof raw === 'string' ? raw.toLowerCase() : raw;
}

/** A cell's address, as HyperFormula gives it. */
interface Address {
  sheet: number;
  row: number;
  col: number;
}

/** One range's values folded for exact lookups: the first and last place of each. */
interface RangeIndex {
  version: number;
  first: Map<unknown, number>;
  last: Map<unknown, number>;
  /** The range's values, unboxed, for a search in sorted order. */
  values: unknown[];
  sheet: number;
  start: Address;
  end: Address;
}

/** The indexes an engine's search holds, by range and by the sheet and column they cover. */
interface Indexes {
  byRange: Map<string, RangeIndex>;
  byColumn: Map<string, Set<string>>;
}

/** Ranges shorter than this are searched value by value: an index would cost more than it saves. */
const INDEXED_FROM = 32;

/** Each engine's search strategy's indexes (a strategy is one engine's). */
const indexesOf = new WeakMap<object, Indexes>();

function indexes(search: object): Indexes {
  let held = indexesOf.get(search);
  if (!held) {
    held = { byRange: new Map(), byColumn: new Map() };
    indexesOf.set(search, held);
  }
  return held;
}

/** Forgets the indexes of every range holding `address`. */
function forgetAt(search: object, address: Address | undefined): void {
  const held = indexesOf.get(search);
  if (!held?.byRange.size) return;
  if (!address) {
    held.byRange.clear();
    held.byColumn.clear();
    return;
  }
  const keys = held.byColumn.get(`${address.sheet}:${address.col}`);
  if (!keys) return;
  for (const key of keys) {
    const index = held.byRange.get(key);
    if (index && (address.row < index.start.row || address.row > index.end.row)) continue;
    held.byRange.delete(key);
    keys.delete(key);
  }
}

/** A value unboxed: a number with its format as the number. */
function unboxed(value: unknown): unknown {
  return value instanceof Object && !(value instanceof CellError) && 'val' in value
    ? (value as { val: unknown }).val
    : value;
}

/** A graph as the search strategy reads it. */
interface Graph {
  computeListOfValuesInRange(range: unknown): unknown[];
  lazilyTransformingAstService: { version(): number };
}

/** An index of values, not kept: for a short range or an array. */
function freshIndex(values: unknown[]): RangeIndex {
  const first = new Map<unknown, number>();
  const last = new Map<unknown, number>();
  const raw = values.map((value) => unboxed(value));
  for (const [i, value] of raw.entries()) {
    const folded = typeof value === 'string' ? value.toLowerCase() : value;
    if (!first.has(folded)) first.set(folded, i);
    last.set(folded, i);
  }
  const origin = { sheet: -1, row: 0, col: 0 };
  return { version: -1, first, last, values: raw, sheet: -1, start: origin, end: origin };
}

/** A range's index, kept by its engine's search until a value in it changes or rows or columns move. */
function indexOf(
  search: { dependencyGraph: Graph },
  range: { start: Address; end: Address },
): RangeIndex {
  const held = indexes(search);
  const rangeKey = `${range.start.sheet}:${range.start.row}:${range.start.col}:${range.end.row}:${range.end.col}`;
  const version = search.dependencyGraph.lazilyTransformingAstService.version();
  const kept = held.byRange.get(rangeKey);
  if (kept && kept.version === version) return kept;
  const index = {
    ...freshIndex(search.dependencyGraph.computeListOfValuesInRange(range)),
    version,
    sheet: range.start.sheet,
    start: range.start,
    end: range.end,
  };
  held.byRange.set(rangeKey, index);
  for (let col = range.start.col; col <= range.end.col; col++) {
    const column = `${range.start.sheet}:${col}`;
    let keys = held.byColumn.get(column);
    if (!keys) held.byColumn.set(column, (keys = new Set()));
    keys.add(rangeKey);
  }
  return index;
}

/** Where a value stands in a sorted search: numbers, text, logical values, then errors. */
function searchRank(value: unknown): number {
  const type = typeOrder(value);
  return type ?? 3;
}

/** Two values in a sorted search's order, as HyperFormula's binarySearch compare, but text in TEXT_ORDER. */
function searchOrder(left: unknown, right: unknown): number {
  const a = searchRank(left);
  const b = searchRank(right);
  if (a !== b) return a - b;
  return a === 3
    ? 0
    : sameTypeOrder(left as number | string | boolean, right as number | string | boolean);
}

/** The last place from `start` to `end` where `holds` is true, by HyperFormula's halving (its findLastMatchingIndex). */
function lastWhere(holds: (place: number) => boolean, start: number, end: number): number {
  let low = start;
  let high = end;
  while (low < high) {
    const pivot = Math.ceil((low + high) / 2);
    if (holds(pivot)) low = pivot;
    else high = pivot - 1;
  }
  return low === high && holds(low) ? low : -1;
}

/**
 * A search in sorted order: HyperFormula's findLastOccurrenceInOrderedRange
 * step for step, over the same places, so a line not in order gives what it
 * gave (Excel's halving, which it follows), with one change: text is
 * compared in TEXT_ORDER, case aside. HyperFormula compared the key, made
 * lower case, with the range's text as written, by character codes, so "c"
 * came after "Cherry" and VLOOKUP("c",…,TRUE) gave Cherry's row (the
 * twenty-second review, should 3).
 */
function sortedSearch(
  all: unknown[],
  key: unknown,
  descending: boolean,
  ifNoMatch: string,
): number {
  let end = all.length - 1;
  while (end >= 0 && all[end] === EmptyValue) end--;
  const order = (value: unknown) =>
    descending ? -searchOrder(key, value) : searchOrder(key, value);
  const nextFilled = (from: number) => {
    for (let place = from; place <= end; place++) if (all[place] !== EmptyValue) return place;
    return -1;
  };
  const same = (value: unknown) =>
    searchRank(value) === searchRank(key) && searchOrder(value, key) === 0;
  let probedEmpty = false;
  const direct = lastWhere(
    (place) => {
      if (all[place] === EmptyValue) probedEmpty = true;
      return order(all[place]) >= 0;
    },
    0,
    end,
  );
  let found = direct;
  if (probedEmpty) {
    if (ifNoMatch === 'returnNotFound' && direct !== -1 && same(all[direct])) return direct;
    const filled: number[] = [];
    for (let place = 0; place <= end; place++) if (all[place] !== EmptyValue) filled.push(place);
    const at = lastWhere((k) => order(all[filled[k]]) >= 0, 0, filled.length - 1);
    found = at === -1 ? -1 : filled[at];
  }
  const value = found === -1 ? EmptyValue : all[found];
  if (found !== -1 && same(value)) return found;
  if (ifNoMatch === 'returnLowerBound') {
    if (found === -1) return descending ? nextFilled(0) : -1;
    if (searchRank(value) !== searchRank(key)) return -1;
    return descending ? nextFilled(found + 1) : found;
  }
  if (ifNoMatch === 'returnUpperBound') {
    if (found === -1) return descending ? -1 : nextFilled(0);
    if (searchRank(value) !== searchRank(key)) return -1;
    return descending ? found : nextFilled(found + 1);
  }
  return -1;
}

/**
 * An exact lookup in a range in no order (VLOOKUP's and MATCH's 0, XLOOKUP's
 * default) matches text whatever its case and, as in Excel, never with other
 * accents: "resume" does not find "résumé". HyperFormula stripped accents
 * too, and did so by reading and normalizing every value of the range on
 * every lookup (String.normalize, then a regular expression): CERS3_Workbook
 * spent most of its 35 s edit there (the round-18 census).
 *
 * The search strategy's basicFind is wrapped on the prototype for that case:
 * a range of INDEXED_FROM values or more is read once into an index of each
 * value folded to lower case, kept until a value in the range changes (the
 * strategy is told of every change: its add, change and remove, which
 * HyperFormula's own column index uses) or a row or column is inserted or
 * removed (the engine's transformation count moves); a shorter one is
 * searched value by value. A search in sorted order or for the nearest value
 * is HyperFormula's as before.
 */
function exactLookupsByCase(): void {
  const probe = HyperFormula.buildEmpty({ licenseKey: 'gpl-v3' });
  try {
    const internals = probe as unknown as Record<
      string,
      { interpreter: { columnSearch: object } } | undefined
    >;
    let proto: object | null = internals[EVALUATOR]?.interpreter.columnSearch ?? null;
    while (proto && !Object.hasOwn(proto, 'basicFind')) proto = Object.getPrototypeOf(proto);
    const strategy = internals[EVALUATOR]?.interpreter.columnSearch;
    const own = strategy ? (Object.getPrototypeOf(strategy) as Record<string, unknown>) : undefined;
    if (!proto || !own || typeof own.add !== 'function' || typeof own.applyChanges !== 'function')
      throw new Error('HyperFormula changed: no basicFind or no change hooks');
    type Find = (
      this: { dependencyGraph: Graph },
      key: unknown,
      range: { range?: { start: Address; end: Address }; valuesFromTopLeftCorner(): unknown[] },
      coordinate: unknown,
      options: SearchOptions,
    ) => number;
    const methods = proto as Record<string, Find>;
    const original = methods.basicFind;
    methods.basicFind = function (key, rangeValue, coordinate, options) {
      const ordered =
        (options.ordering ?? 'none') !== 'none' ||
        (options.ifNoMatch ?? 'returnNotFound') !== 'returnNotFound';
      if (ordered) {
        const raw = unboxed(key);
        const type = typeOrder(raw);
        if (type === undefined) return original.call(this, key, rangeValue, coordinate, options);
        const range = rangeValue.range;
        const size = range
          ? (range.end.row - range.start.row + 1) * (range.end.col - range.start.col + 1)
          : 0;
        const index =
          range && size >= INDEXED_FROM
            ? indexOf(this, range)
            : freshIndex(
                range
                  ? this.dependencyGraph.computeListOfValuesInRange(range)
                  : rangeValue.valuesFromTopLeftCorner(),
              );
        return sortedSearch(
          index.values,
          raw,
          options.ordering === 'desc',
          options.ifNoMatch ?? 'returnNotFound',
        );
      }
      const wanted = lookupKey(key);
      const last = options.returnOccurrence === 'last';
      const range = rangeValue.range;
      const size = range
        ? (range.end.row - range.start.row + 1) * (range.end.col - range.start.col + 1)
        : 0;
      if (!range || size < INDEXED_FROM) {
        const values = range
          ? this.dependencyGraph.computeListOfValuesInRange(range)
          : rangeValue.valuesFromTopLeftCorner();
        if (last) {
          for (let i = values.length - 1; i >= 0; i--)
            if (lookupKey(values[i]) === wanted) return i;
          return -1;
        }
        for (let i = 0; i < values.length; i++) if (lookupKey(values[i]) === wanted) return i;
        return -1;
      }
      const index = indexOf(this, range);
      return (last ? index.last : index.first).get(wanted) ?? -1;
    };
    // what the strategy is told of a value changed forgets the indexes holding it; anything larger
    // (values moved, columns or a sheet taken away, a batch of changes) forgets them all
    const hooks = own as Record<string, (this: object, ...args: unknown[]) => unknown>;
    for (const [name, at] of [
      ['add', 1],
      ['remove', 1],
      ['change', 2],
    ] as const) {
      const was = hooks[name];
      hooks[name] = function (this: object, ...args: unknown[]) {
        forgetAt(this, args[at] as Address);
        return was.apply(this, args);
      };
    }
    for (const name of [
      'applyChanges',
      'moveValues',
      'removeValues',
      'addColumns',
      'removeColumns',
      'removeSheet',
    ]) {
      const was = hooks[name];
      if (typeof was !== 'function') throw new Error(`HyperFormula changed: no ${name}`);
      hooks[name] = function (this: object, ...args: unknown[]) {
        forgetAt(this, undefined);
        return was.apply(this, args);
      };
    }
  } finally {
    probe.destroy();
  }
}

/**
 * COUNTBLANK counts a cell whose formula gives "" as Excel does: HyperFormula
 * counted only cells with nothing in them, so =IF(A3>0,A3*2,"") left blank
 * was not counted (the twenty-second review, must 1). The method is replaced
 * on the prototype, and does what HyperFormula's did with that one change.
 */
function countBlankCountsEmptyText(): void {
  type RunFunction = (
    args: unknown,
    state: unknown,
    metadata: unknown,
    fn: (...values: unknown[]) => unknown,
  ) => unknown;
  interface Plugin {
    runFunction: RunFunction;
    metadata(name: string): unknown;
  }
  const plugin = HyperFormula.getFunctionPlugin('COUNTBLANK')?.prototype as
    Record<string, unknown> | undefined;
  if (!plugin || typeof plugin['countblank'] !== 'function')
    throw new Error('HyperFormula changed: no COUNTBLANK');
  plugin['countblank'] = function (this: Plugin, ast: { args: unknown }, state: unknown) {
    return this.runFunction(ast.args, state, this.metadata('COUNTBLANK'), (...values) =>
      values.reduce<number>(
        (count, value) => (value === EmptyValue || value === '' ? count + 1 : count),
        0,
      ),
    );
  };
}

/** A criterion as HyperFormula's builder gives it: what it was, and the test of a value. */
interface Criterion {
  raw: unknown;
  lambda: (value: unknown) => boolean;
}

/** A text-order criterion: "<c", ">=Smith" and the like, with the operator and the text. */
const TEXT_CRITERION = /^(<=|>=|<(?![>=])|>(?!=))([\s\S]+)$/;

/**
 * The criteria of COUNTIF, SUMIF, AVERAGEIF, MAXIFS, MINIFS, their -IFS forms
 * and the database functions, where HyperFormula differed from Excel (the
 * twenty-second review):
 * - "" matches an empty cell and a cell whose formula gives "", as in Excel
 *   (must 1); "=" still matches only an empty cell, and "<>" every cell that is
 *   not empty, "" from a formula included, as in Excel. HyperFormula matched
 *   only empty cells for "".
 * - "<c", ">=Smith" and the other orders with text compare text in Excel's
 *   order, case aside (TEXT_ORDER); a number or a logical value never matches
 *   one, nor does an empty cell. HyperFormula gave #VALUE! (minor 3).
 * Numbers, dates written as text, logical values and wildcards are
 * HyperFormula's as before. The builder's fromCellValue is wrapped on the
 * prototype, reached through a probe engine's interpreter.
 */
function criteriaAsExcel(): void {
  const probe = HyperFormula.buildEmpty({ licenseKey: 'gpl-v3' });
  try {
    const internals = probe as unknown as Record<
      string,
      { interpreter: { criterionBuilder: object } } | undefined
    >;
    const builder = internals[EVALUATOR]?.interpreter.criterionBuilder;
    const proto = builder ? (Object.getPrototypeOf(builder) as Record<string, unknown>) : undefined;
    const original = proto?.['fromCellValue'];
    if (!proto || typeof original !== 'function')
      throw new Error('HyperFormula changed: no criterion builder');
    type Helper = { coerceToMaybeNumber(text: string): unknown };
    proto['fromCellValue'] = function (
      this: unknown,
      raw: unknown,
      helper: Helper,
    ): Criterion | undefined {
      if (raw === '') return { raw, lambda: (value) => value === EmptyValue || value === '' };
      const order = typeof raw === 'string' ? TEXT_CRITERION.exec(raw) : null;
      if (order) {
        const [, operator, text] = order;
        const lower = text.toLowerCase();
        if (
          helper.coerceToMaybeNumber(text) === undefined &&
          lower !== 'true' &&
          lower !== 'false'
        ) {
          const holds = (cmp: number) =>
            operator === '<'
              ? cmp < 0
              : operator === '<='
                ? cmp <= 0
                : operator === '>'
                  ? cmp > 0
                  : cmp >= 0;
          return {
            raw,
            lambda: (value) => typeof value === 'string' && holds(TEXT_ORDER.compare(value, text)),
          };
        }
      }
      return (original as (raw: unknown, helper: Helper) => Criterion | undefined).call(
        this,
        raw,
        helper,
      );
    };
  } finally {
    probe.destroy();
  }
}

/** Two numbers equal to 15 significant digits, the digits Excel keeps. */
function sameTo15Digits(a: number, b: number): boolean {
  return a !== 0 && b !== 0 && Number(a.toPrecision(15)) === Number(b.toPrecision(15));
}

/** A number type as HyperFormula holds one: a plain number, or a dated or currency one with `val`. */
type Numeric = number | { val: number; format?: string };

/** A result made 0, its kind (a date, a currency) kept. */
function zeroOf(result: Numeric): Numeric {
  if (typeof result === 'number') return 0;
  const Kind = result.constructor as new (val: number, format?: string) => Numeric;
  return new Kind(0, result.format);
}

/** The sheet HyperFormula computes defined names on (its NamedExpressions.SHEET_FOR_WORKBOOK_EXPRESSIONS). */
const NAMES_SHEET = -1;

/**
 * A sum or difference whose operands are equal to 15 significant digits is
 * 0 in Excel only when it is the formula's last operation: =0.5-0.4-0.1 is 0,
 * while =(0.5-0.4-0.1)*1, =(0.5-0.4-0.1) and =SUM(0.5,-0.4,-0.1) keep the
 * remainder, -2.78E-17 (Microsoft, "Floating-point arithmetic may give
 * inaccurate results in Excel"). HyperFormula's smart rounding zeroed
 * instead at every + and - and in SUM, inside a formula as well as at its
 * end, and only within 1e-15 of the left operand: Annex 5f's
 * =AK5-SUM($J$5:$M$5), two numbers of 5.7 billion agreeing to 15 digits,
 * gave 0.0000067 where Excel gives 0 (the round-20 census).
 *
 * So: the arithmetic helper's zeroing is turned off in each engine (its
 * actualEps, read by + and - and SUM, is 0), comparisons keep the config's
 * tolerance (floatCmp reads precisionEpsilon itself), and a formula whose top
 * operation is + or - is evaluated here, its two operands as HyperFormula
 * evaluates them and their sum or difference made 0 when they agree to 15
 * digits. An array's elements each so, as HyperFormula combines arrays.
 *
 * The same wrapper keeps a defined name over one empty cell empty: HyperFormula
 * computes a name as a formula of its own, and made its empty value 0 there,
 * so Field="" was FALSE, ISBLANK(Field) FALSE, LEN(Field) 1 and Field&"!"
 * "0!" (CERS3's Validator, =AND(INDEX(IHZ_DET_HAZONBOARD,1,1)="",…), FALSE
 * where Excel stored TRUE; tests/engine/empty-name-cell.test.ts).
 */
function lastOperationRounding(): void {
  const probe = HyperFormula.buildEmpty({ licenseKey: 'gpl-v3' });
  try {
    interface Helper {
      actualEps: number;
      config: { smartRounding: boolean; precisionEpsilon: number };
      coerceScalarToNumberOrError(value: unknown): unknown;
      floatCmp(left: unknown, right: unknown): number;
    }
    interface Interpreter {
      arithmeticHelper: Helper;
      evaluateAst(ast: unknown, state: unknown): unknown;
      binaryRangeWrapper(
        op: (a: unknown, b: unknown) => unknown,
        left: unknown,
        right: unknown,
        state: unknown,
      ): unknown;
      plusOp(a: unknown, b: unknown): unknown;
      minusOp(a: unknown, b: unknown): unknown;
    }
    const evaluator = (
      probe as unknown as Record<string, { interpreter: Interpreter } | undefined>
    )[EVALUATOR];
    const helperProto = evaluator
      ? (Object.getPrototypeOf(evaluator.interpreter.arithmeticHelper) as Record<string, unknown>)
      : undefined;
    const evaluatorProto = evaluator
      ? (Object.getPrototypeOf(evaluator) as Record<string, unknown>)
      : undefined;
    const original = evaluatorProto?.['evaluateAstToCellValue'];
    if (
      !helperProto ||
      !evaluatorProto ||
      typeof helperProto['floatCmp'] !== 'function' ||
      typeof original !== 'function'
    )
      throw new Error('HyperFormula changed: no floatCmp or evaluateAstToCellValue');
    // comparisons: within the config's tolerance, as before, whatever actualEps is
    helperProto['floatCmp'] = function (this: Helper, leftArg: unknown, rightArg: unknown): number {
      const left = numberOf(leftArg) ?? 0;
      const right = numberOf(rightArg) ?? 0;
      const mod = 1 + (this.config.smartRounding ? this.config.precisionEpsilon : 0);
      if (right >= 0 && left * mod >= right && left <= right * mod) return 0;
      if (right <= 0 && left * mod <= right && left >= right * mod) return 0;
      return left > right ? 1 : -1;
    };
    evaluatorProto['evaluateAstToCellValue'] = function (
      this: { interpreter: Interpreter; config: { evaluateNullToZero: boolean } },
      ast: { type?: string; left?: unknown; right?: unknown },
      state: { formulaAddress?: { sheet: number } },
    ) {
      const interpreter = this.interpreter;
      const helper = interpreter.arithmeticHelper;
      if (helper.actualEps !== 0) helper.actualEps = 0;
      // a defined name: what it refers to, an empty cell left empty (Field="" is TRUE, LEN(Field)
      // 0), the formula reading it making it 0 only if it ends there (=Field); and no
      // last-operation rounding, the name being an operand of the formula reading it
      if (state.formulaAddress?.sheet === NAMES_SHEET) return interpreter.evaluateAst(ast, state);
      if (ast.type !== 'PLUS_OP' && ast.type !== 'MINUS_OP')
        return (original as (ast: unknown, state: unknown) => unknown).call(this, ast, state);
      const minus = ast.type === 'MINUS_OP';
      const last = (a: unknown, b: unknown) => {
        const result = minus ? interpreter.minusOp(a, b) : interpreter.plusOp(a, b);
        const x = numberOf(helper.coerceScalarToNumberOrError(a));
        const y = numberOf(helper.coerceScalarToNumberOrError(b));
        if (x === undefined || y === undefined || numberOf(result) === undefined) return result;
        return sameTo15Digits(x, minus ? y : -y) ? zeroOf(result as Numeric) : result;
      };
      const left = interpreter.evaluateAst(ast.left, state);
      const right = interpreter.evaluateAst(ast.right, state);
      const value = interpreter.binaryRangeWrapper(last, left, right, state);
      // as HyperFormula's: an empty result is 0 where the config says so
      return value === EmptyValue && this.config.evaluateNullToZero ? 0 : value;
    };
  } finally {
    probe.destroy();
  }
}

/** Why a number made text is not computed: below 0.0001, the form Excel writes it in is not certain. */
export const UNCERTAIN_NUMBER_TEXT = 'A number Excel may write as text in another form';

/**
 * A number as Excel writes it when a formula makes it text (`&`, LEN,
 * CONCATENATE): General, to the 15 significant digits Excel keeps, in
 * scientific form from 1E+15 (1E+20, 1.23456789012346E+16). Null below
 * 0.0001, where the form Excel picks is not certain.
 */
export function excelNumberText(value: number): string | null {
  const held = excelDigits(value);
  if (held === 0) return '0';
  const size = Math.abs(held);
  if (size >= 1e15) return held.toExponential().replace('e', 'E');
  if (size < 1e-4) return null;
  return String(held);
}

/** A value about to be made text: a number (a date's or a percentage's too) as Excel writes it. */
export function asExcelText(value: unknown): unknown {
  const raw =
    typeof value === 'number'
      ? value
      : value instanceof Object &&
          !(value instanceof CellError) &&
          typeof (value as { val?: unknown }).val === 'number'
        ? (value as { val: number }).val
        : undefined;
  if (raw === undefined) return value;
  return excelNumberText(raw) ?? new CellError(ErrorType.VALUE, UNCERTAIN_NUMBER_TEXT);
}

type Coerce = (this: unknown, ...args: unknown[]) => unknown;

/**
 * HyperFormula makes a number text with JavaScript's own form
 * (0.30000000000000004, 100000000000000000000). Its functions' text
 * arguments and the text joins of CONCAT and TEXTJOIN take Excel's instead,
 * through the two methods that make them (`&` is in recalc.ts, countText).
 */
function numbersAsExcelText(): void {
  const plugin = FunctionPlugin.prototype as unknown as Record<string, Coerce>;
  const coerce = plugin['coerceToType'];
  if (typeof coerce !== 'function') throw new Error('HyperFormula changed: no coerceToType');
  plugin['coerceToType'] = function (this: unknown, arg: unknown, type: unknown, state: unknown) {
    const wanted = (type as { argumentType?: unknown }).argumentType;
    if (wanted === FunctionArgumentType.STRING) {
      const text = asExcelText(arg);
      if (text !== arg) return text;
    }
    // empty text where a logical is wanted (IF's condition, NOT): Excel's #VALUE!, where
    // HyperFormula read FALSE (the twenty-first review: IF over a cell a formula left "")
    if (wanted === FunctionArgumentType.BOOLEAN && arg === '')
      return new CellError(ErrorType.VALUE, 'Empty text is no logical');
    return coerce.call(this, arg, type, state);
  };
  const textPlugin = HyperFormula.getFunctionPlugin('TEXTJOIN')?.prototype as
    Record<string, Coerce> | undefined;
  const flatten = textPlugin?.['flattenArgToStrings'];
  if (!textPlugin || typeof flatten !== 'function')
    throw new Error('HyperFormula changed: no flattenArgToStrings');
  textPlugin['flattenArgToStrings'] = function (this: unknown, arg: unknown) {
    const range = arg as { valuesFromTopLeftCorner?: () => unknown[] };
    const values =
      typeof range.valuesFromTopLeftCorner === 'function' ? range.valuesFromTopLeftCorner() : [arg];
    const out: unknown[] = [];
    for (const value of values) {
      const text = asExcelText(value);
      if (text instanceof CellError) return text;
      const flat = flatten.call(this, text);
      if (!Array.isArray(flat)) return flat;
      for (const item of flat as unknown[]) out.push(item);
    }
    return out;
  };
}

/**
 * The arguments, by function and place from 0, where Excel takes a whole
 * number and truncates a fraction (an index, a count, a position, a number
 * of months), which HyperFormula takes otherwise: as given (MID's start and
 * count, FIND's and SEARCH's start, ADDRESS's row and column, ISEVEN and
 * ISODD), as an index past the range (VLOOKUP's and HLOOKUP's column or row:
 * #REF!), or as an error (CHOOSE's index: #NUM!; EDATE's and EOMONTH's
 * months). Excel's pages say "truncated" for CHOOSE, EDATE, EOMONTH, ISEVEN
 * and ISODD; for the rest it is what Excel and LibreOffice give alike
 * (coercion-table.test.ts, realcheck r17 F11). INDEX is ExcelRounding's own.
 * The engineering functions' number and places (DEC2BIN to HEX2OCT, BASE):
 * Excel's pages say "truncated", HyperFormula converts the fraction too
 * (DEC2BIN(5.9) is "101.111…") and pads to the places rounded up (the
 * nineteenth review, minor 2; the sweep in number-conversion.test.ts).
 * BITLSHIFT's and BITRSHIFT's shift, which HyperFormula refuses a fraction
 * for, are left: Excel's page does not say.
 */
const TRUNCATED: Record<string, number[]> = {
  CHOOSE: [0],
  MID: [1, 2],
  FIND: [2],
  SEARCH: [2],
  ADDRESS: [0, 1, 2],
  EDATE: [0, 1],
  EOMONTH: [0, 1],
  ISEVEN: [0],
  ISODD: [0],
  VLOOKUP: [2],
  HLOOKUP: [2],
  DEC2BIN: [0, 1],
  DEC2OCT: [0, 1],
  DEC2HEX: [0, 1],
  BIN2OCT: [1],
  BIN2HEX: [1],
  OCT2BIN: [1],
  OCT2HEX: [1],
  HEX2BIN: [1],
  HEX2OCT: [1],
  BASE: [0, 2],
};

/** Marks an argument's metadata as one Excel truncates (read by the coercion `truncatedArguments` puts in place). */
const TRUNCATE = Symbol('truncated to a whole number');

type Parameter = { argumentType: FunctionArgumentType; [TRUNCATE]?: true };

/**
 * Each argument of TRUNCATED taken as a number and truncated, after
 * HyperFormula's own coercion (text "2" and TRUE read as numbers as before):
 * its metadata marked, an INTEGER one (which HyperFormula refuses a fraction
 * for) made NUMBER, and the one coercion method every argument goes through
 * wrapped, on the prototype; installing throws if HyperFormula no longer has either.
 */
function truncatedArguments(): void {
  for (const [name, places] of Object.entries(TRUNCATED)) {
    const plugin = HyperFormula.getFunctionPlugin(name) as
      { implementedFunctions?: Record<string, { parameters?: Parameter[] }> } | undefined;
    const parameters = plugin?.implementedFunctions?.[name]?.parameters;
    if (!parameters) throw new Error(`HyperFormula changed: no parameters for ${name}`);
    for (const place of places) {
      const parameter = parameters[place];
      if (!parameter) throw new Error(`HyperFormula changed: ${name} has no argument ${place + 1}`);
      parameters[place] = {
        ...parameter,
        argumentType:
          parameter.argumentType === FunctionArgumentType.INTEGER
            ? FunctionArgumentType.NUMBER
            : parameter.argumentType,
        [TRUNCATE]: true,
      };
    }
  }
  const plugin = FunctionPlugin.prototype as unknown as Record<string, Coerce>;
  const coerce = plugin['coerceToType'];
  if (typeof coerce !== 'function') throw new Error('HyperFormula changed: no coerceToType');
  plugin['coerceToType'] = function (this: unknown, arg: unknown, type: unknown, state: unknown) {
    const value = coerce.call(this, arg, type, state);
    if (!(type as Parameter)[TRUNCATE]) return value;
    if (typeof value === 'number') return Math.trunc(value);
    const raw = value instanceof Object ? (value as { val?: unknown }).val : undefined;
    return typeof raw === 'number' && !(value instanceof CellError) ? Math.trunc(raw) : value;
  };
}

/** Put Excel's rounding in place of HyperFormula's, before the first workbook is built. */
export function installExcelRounding(): void {
  if (registered) return;
  HyperFormula.registerFunctionPlugin(ExcelRounding);
  emptyTextIsNoNumber();
  textComparesAsText();
  sheetPlaces();
  exactLookupsByCase();
  countBlankCountsEmptyText();
  criteriaAsExcel();
  lastOperationRounding();
  numbersAsExcelText();
  truncatedArguments();
  fifteenDigitsAtAnyMagnitude();
  registered = true;
}
