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
    const fromCells = NAMES_CELLS.has((arg as { type?: string }).type ?? '');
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
  numbersAsExcelText();
  truncatedArguments();
  fifteenDigitsAtAnyMagnitude();
  registered = true;
}
