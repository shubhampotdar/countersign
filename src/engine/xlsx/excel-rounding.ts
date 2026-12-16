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
  ErrorType,
  FunctionArgumentType,
  FunctionPlugin,
  HyperFormula,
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

type Ast = { args: unknown[] };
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
  };

  private call(name: string, ast: Ast, state: unknown, fn: (...args: number[]) => unknown) {
    return (this.runFunction as unknown as Run)(ast.args, state, this.metadata(name), fn);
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
    if ((type as { argumentType?: unknown }).argumentType === FunctionArgumentType.STRING) {
      const text = asExcelText(arg);
      if (text !== arg) return text;
    }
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

/** Put Excel's rounding in place of HyperFormula's, before the first workbook is built. */
export function installExcelRounding(): void {
  if (registered) return;
  HyperFormula.registerFunctionPlugin(ExcelRounding);
  emptyTextIsNoNumber();
  numbersAsExcelText();
  fifteenDigitsAtAnyMagnitude();
  registered = true;
}
