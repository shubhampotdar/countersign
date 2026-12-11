/**
 * Cell values: dates as Excel serial numbers, equality (exact for constants,
 * at Excel's 15 significant digits for a formula's value),
 * display text through the cell's number format, and what a person typed
 * into a cell editor.
 */
import SSF from 'ssf';
import { formulaProblem } from '../common/formula-shape';
import { KNOWN_FUNCTIONS, notStoredWhenTyped } from './excel-functions';
import { excelDigits } from './excel-rounding';
import { functionCalls, storedFormula } from './stored-form';
import type { CellValue } from './types';

/** Day zero of Excel's 1900 date system (it counts the fictional 29 Feb 1900, hence the 30th). */
const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
const MS_PER_DAY = 86_400_000;

/** Decimals shown for a number without a format: enough for rates, short enough to read. */
const UNFORMATTED_PRECISION = 1e6;

/** Days from 1900's day 0 to 1904's: the difference between a date's serial number in the two systems. */
export const DAYS_1900_TO_1904 = 1462;

/** A date's serial number, in the 1904 system when `date1904` (a workbook saved that way). */
export function dateToSerial(d: Date, date1904: boolean): number {
  return (d.getTime() - EXCEL_EPOCH) / MS_PER_DAY - (date1904 ? DAYS_1900_TO_1904 : 0);
}

export function serialToDate(n: number): Date {
  return new Date(EXCEL_EPOCH + Math.round(n * MS_PER_DAY));
}

/**
 * Numeric view of a value, to compare, subtract or show (dates become serial
 * numbers). A date value is a day, whatever the workbook's date system, so it
 * is read in the 1900 system the formatter (SSF) counts in; it is never what
 * is written to a cell: the writers call `dateToSerial` with the workbook's.
 */
export function numericValue(v: CellValue): number | null {
  if (typeof v === 'number') return v;
  if (v && typeof v === 'object' && 'date' in v) return dateToSerial(new Date(v.date), false);
  return null;
}

export function isError(v: CellValue): v is { error: string } {
  return !!v && typeof v === 'object' && 'error' in v;
}

/**
 * Whether two constants are the same: the same number exactly (a date as its
 * serial number), the same text, the same error, or both empty. A typed value,
 * an input in a diff, a merge's decision and the self-check compare constants
 * this way: a cent on twelve million is a change.
 */
export function sameConstant(a: CellValue, b: CellValue): boolean {
  return sameValueBy(a, b, (x, y) => x === y);
}

/**
 * Whether two values of a formula are the same: numbers at the 15 significant
 * digits Excel keeps (Excel and HyperFormula round the last binary digits of
 * a long calculation differently, and Excel shows and stores only 15), the
 * rest as constants. Used only to decide whether a formula's value moved.
 */
export function sameComputed(a: CellValue, b: CellValue): boolean {
  return sameValueBy(a, b, (x, y) => x === y || excelDigits(x) === excelDigits(y));
}

function sameValueBy(
  a: CellValue,
  b: CellValue,
  sameNumber: (x: number, y: number) => boolean,
): boolean {
  if (a === b) return true;
  const numberA = numericValue(a);
  const numberB = numericValue(b);
  if (numberA !== null && numberB !== null) return sameNumber(numberA, numberB);
  if ((a === null || a === '') && (b === null || b === '')) return true;
  if (isError(a) && isError(b)) return a.error === b.error;
  if (typeof a === 'string' && typeof b === 'string') return a === b;
  return JSON.stringify(a) === JSON.stringify(b);
}

export function valueToString(v: CellValue): string {
  if (v === null) return '';
  if (typeof v === 'object') return 'error' in v ? v.error : v.date;
  return String(v);
}

export function formatValue(v: CellValue, numFmt?: string): string {
  if (v === null) return '';
  if (isError(v)) return v.error;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'string') return v;
  const n = numericValue(v);
  if (n === null) return valueToString(v);
  const format = numFmt && numFmt !== 'General' ? numFmt : undefined;
  try {
    if (format) return SSF.format(format, n).trim();
  } catch {
    // a format code SSF cannot read: show the plain number below
  }
  if (typeof v === 'object' && 'date' in v) return v.date.slice(0, 10);
  if (Number.isInteger(n)) return String(n);
  return String(Math.round(n * UNFORMATTED_PRECISION) / UNFORMATTED_PRECISION);
}

/** The format a date typed into a cell gets when the cell's own format is no date's. */
export const TYPED_DATE_FORMAT = 'yyyy-mm-dd';

/** The formats a typed time, or a date and a time, gets when the cell's own format does not show it. */
const TIME_FORMATS = ['h:mm', 'h:mm:ss', 'h:mm:ss.000'];
/** The formats a whole number and a fraction (1 1/2) gets, by its denominator's digits, as Excel gives them. */
const FRACTION_FORMATS = ['# ?/?', '# ??/??', '# ???/???'];
export const TYPED_FORMATS: ReadonlySet<string> = new Set([
  TYPED_DATE_FORMAT,
  ...FRACTION_FORMATS,
  ...TIME_FORMATS.flatMap((time) => [time, `${time} AM/PM`]),
  ...TIME_FORMATS.map((time) => `${TYPED_DATE_FORMAT} ${time}`),
  ...TIME_FORMATS.map((time) => `${TYPED_DATE_FORMAT} ${time} AM/PM`),
]);

/** Whether a cell's format shows what `wanted` (a typed format) does: a date's day, a time's hours. */
function shows(numFmt: string, wanted: string): boolean {
  if (!SSF.is_date(numFmt)) return false;
  const code = numFmt.replaceAll(/"[^"]*"|\\./g, '');
  return (!/h/i.test(wanted) || /h/i.test(code)) && (!/y/i.test(wanted) || /[yd]/i.test(code));
}

/**
 * A typed value's number format: a date keeps a date format, and gets one
 * where the cell had none; a time, or a date and a time, keeps a format that
 * shows its hours (and its day), and gets `wanted`, the one its typing reads
 * as, where the cell had none that does.
 */
export function typedFormat(
  value: CellValue,
  numFmt: string | undefined,
  wanted?: string,
): string | undefined {
  // a fraction shows in the cell's own format; one with none (General) gets the fraction's
  if (wanted && FRACTION_FORMATS.includes(wanted))
    return numFmt && numFmt !== 'General' ? numFmt : wanted;
  if (wanted) return numFmt && shows(numFmt, wanted) ? numFmt : wanted;
  const isDate = !!value && typeof value === 'object' && 'date' in value;
  if (!isDate || (numFmt && SSF.is_date(numFmt))) return numFmt;
  return TYPED_DATE_FORMAT;
}

/** A number without its sign: an optional $, digits (in threes between commas, or not), a fraction, an exponent. */
const UNSIGNED = String.raw`\$?(?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.\d*)?(?:[eE][+-]?\d+)?`;
/** A typed number: signed, or in parentheses (negative), and a percentage with % after. */
const TYPED_NUMBER = new RegExp(String.raw`^(?:([+-]?)(${UNSIGNED})|\((${UNSIGNED})\))(\s*%)?$`);
/** Written only as numbers are (digits, signs, $, commas, dots, spaces, parentheses, %), but none of the forms read. */
const NUMBER_LIKE = /^[+\-(]*\$?[+-]?[\d., ]*\d[\d., ]*(?:[eE][+-]?\d+)?[ ]*[)%]*$/;
/** Written as a date or a time is, in a form not read: numbers between / . or -, a month without a year. */
const DATE_LIKE = [
  /^\d{1,4}[/.-]\d{1,2}(?:[/.-]\d{1,4})?(?:[\sT]+\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:\s*[ap]\.?m\.?)?)?$/i,
  /^\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:\s*[ap]\.?m\.?)?$/i,
];
/** A day and a month name with no year or a short one (5 Jan, Jan 5, 5-Jan-24). */
const NAMED_DAY =
  /^(?:\d{1,2}[\s-]*([A-Za-z]{3,9})\.?(?:[\s,-]+\d{1,2})?|([A-Za-z]{3,9})\.?[\s-]+\d{1,2}(?:,?\s+\d{1,2})?)$/;

/** A whole number, a space and a fraction: 1 1/2, -2 3/4, 0 1/8 (the 0 makes 1/8 no date). */
const MIXED_FRACTION = /^([+-]?)(\d{1,15}) (\d{1,15})\/(\d{1,3})$/;
/** Ordinary spaces, tabs and line ends at either end: what Excel trims from a typed number (not a no-break space). */
const ORDINARY_SPACE = /^[ \t\r\n]+|[ \t\r\n]+$/g;
/** What every refusal of a typed value ends with: the way to keep what was typed. */
export const KEEP_AS_TEXT = 'or put an apostrophe first to keep it as text';

/** A refusal of a typed value: why, and what to type instead, then the apostrophe (KEEP_AS_TEXT). */
function refusal(why: string): { value: null; refused: string } {
  return { value: null, refused: `${why}; ${KEEP_AS_TEXT}` };
}

/** The forms a typed value is read in, said in each refusal and in docs/cli.md. */
export const TYPED_FORMS =
  'a number as 1234.5, 1,234.5, -1234.5, (1,234.5), $1,234.5, $-5, 1.5E+3, 50% or 1 1/2; a date as 2024-03-04, 2024/03/04, 4 Mar 2024 or March 4, 2024; a time as 9:30, 9:30:15 or 9:30 PM; a date and a time as 2024-03-04 09:30; TRUE or FALSE; a formula after =';

/** A clock time as typed: hours, minutes, seconds and their thousandths, AM or PM. */
const CLOCK = String.raw`(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?(?:\s*([ap])\.?m\.?)?`;
const TIME = new RegExp(`^${CLOCK}$`, 'i');
/** A date (any form a typed date is read in), then a time after a space; an ISO date, a T, a time. */
const DATE_AND_TIME = new RegExp(`^(.*\\S)\\s+(${CLOCK})$`, 'i');
const ISO_DATE_T_TIME = new RegExp(`^(\\d{4}-\\d{1,2}-\\d{1,2})T(${CLOCK})$`, 'i');
/** A time, alone or after an ISO date, with a zone or an offset: Z, +05:30, -0800. */
const ZONED = new RegExp(
  `^(?:\\d{4}-\\d{1,2}-\\d{1,2}[\\sT])?(?:${CLOCK})?\\s*(?:Z|[+-]\\d{2}:?\\d{2})$`,
  'i',
);
/** The thousandths of a second: what a cell's format shows at most (ss.000), so what is kept. */
const MOST_SECOND_DIGITS = 3;
const SECONDS_PER_DAY = 86_400;

/**
 * What a user typed in a cell editor, read by one strict grammar
 * (TYPED_FORMS; docs/cli.md):
 *
 * - `=` and more first: a formula, when it is whole (formulaProblem: its
 *   brackets and quotes closed, its operators with what they apply to),
 *   else refused saying what is wrong; nothing: the cell is cleared;
 * - an apostrophe first: the rest is text, as typed;
 * - TRUE or FALSE in any case: a logical value;
 * - a date: ISO, a day with a month's name and a four-digit year, or day and
 *   month in numbers with a four-digit year when only one reading is a day of
 *   the calendar; never guessed: read two ways, `refused` gives both ISO
 *   forms, and a form that is no day of the calendar (2024-02-30) stays text;
 * - a number: an optional sign, an optional $, digits plain or in threes
 *   between commas, a fraction, an exponent; in parentheses, negative; with %
 *   after, a percentage. Past 15 significant digits it keeps the first 15, as
 *   Excel does, and says so in `cut`; past Excel's largest number it is refused;
 *   $-5 as -$5; a whole number, a space and a fraction (1 1/2, 0 1/8) is the
 *   number, with a fraction format for a cell that has none;
 * - anything else written only as numbers are (1,50; 1.234,50; 100); --1) or
 *   as a date or a time in another form (3/4/24, 1/2, 5 Jan, 9:30): refused,
 *   since reading it would be guessing (1,50 is 150 in one country and 1.5
 *   in another);
 * - anything else: text, exactly as typed, its spaces included.
 *
 * Ordinary spaces around a value are trimmed, as Excel trims them; a no-break
 * space is not, and what it holds stays text, as in Excel. Every refusal says
 * why, what to type, and that an apostrophe first keeps what was typed as
 * text (`refusal`). The caller refuses an edit whose input is `refused`.
 */
export function parseUserInput(input: string): {
  formula?: string;
  value: CellValue;
  /** the number format a typed time, or a date and a time, reads as (`typedFormat`) */
  format?: string;
  refused?: string;
  /** the number stored, when it kept only the first 15 of the significant digits typed, as Excel does */
  cut?: string;
} {
  if (input === '') return { value: null };
  if (input.startsWith('=') && input.length > 1) {
    // a formula is whole, or refused saying what is wrong: never written for Excel to refuse
    const problem = formulaProblem(input.slice(1));
    if (problem) return refusal(`“${input}” is not a whole formula: ${problem}; type it whole`);
    // stored as Excel stores it, or refused saying why: never written for Excel to read as #NAME?
    const unstored = notStorable(input.slice(1));
    if (unstored) return refusal(`“${input}” ${unstored}`);
    return { formula: storedFormula(input.slice(1)), value: null };
  }
  // Excel's convention: a leading apostrophe makes the rest text
  if (input.startsWith("'")) return { value: input.slice(1) };
  // ordinary spaces only: Excel keeps a no-break space, and what it holds stays text
  const trimmed = input.replace(ORDINARY_SPACE, '');
  if (/^(true|false)$/i.test(trimmed)) return { value: trimmed.toUpperCase() === 'TRUE' };
  const date = typedDate(trimmed);
  if (date === 'text') return { value: input };
  if (typeof date === 'string') return refusal(date);
  if (date) return { value: date };
  const time = typedTime(trimmed);
  if (time === 'text') return { value: input };
  if (typeof time === 'string') return refusal(time);
  if (time) return time;
  const fraction = mixedFraction(trimmed);
  if (fraction) return fraction;
  const number = typedNumber(trimmed);
  if (typeof number === 'string') return refusal(number);
  if (number) return number;
  const shown = `“${trimmed}”`;
  if (NUMBER_LIKE.test(trimmed))
    return refusal(
      `${shown} is written like a number but in none of the forms read, and a number is not guessed: type ${TYPED_FORMS.split(';')[0]}`,
    );
  const named = NAMED_DAY.exec(trimmed);
  if (
    DATE_LIKE.some((pattern) => pattern.test(trimmed)) ||
    (named && monthNamed(named[1] ?? named[2]))
  )
    return refusal(
      `${shown} is written like a date or a time but in none of the forms read, and a date is not guessed: type ${TYPED_FORMS.split('; ')[1]}, with a four-digit year; ${TYPED_FORMS.split('; ')[2]}; or ${TYPED_FORMS.split('; ')[3]}`,
    );
  return { value: input };
}

/** An error Excel has, written in a formula. */
const ERROR_LITERAL =
  /#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!)/iy;
/** A range of more than one cell: two cells, two columns or two rows around a colon. */
const RANGE =
  /(?:\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)(?![\w(])/y;

/**
 * Why a typed formula (a whole one) cannot be stored as Excel stores it, or
 * undefined when it can (the tenth review, must 1): a function Excel does not
 * have (it could be neither stored right nor computed); one Excel stores in
 * more than a prefix (notStoredWhenTyped); `@` and a spill reference (`A1#`),
 * which Excel stores as functions of its own; and a range of several cells
 * where one value is expected, outside every function's brackets (=B1:B3*2),
 * which Excel reads as several values, spilling, where a formula stored
 * without dynamic-array data reads one. A function that spills is found when
 * the formula is computed (recalcModel's `spilled`).
 */
function notStorable(formula: string): string | undefined {
  for (const call of functionCalls(formula)) {
    if (!KNOWN_FUNCTIONS.has(call.name))
      return `calls ${call.name}, which is not a function Excel has, so it could be neither stored as Excel stores it nor computed: type the function's name as Excel spells it`;
    const why = notStoredWhenTyped(call.name);
    if (why) return `calls ${call.name}: ${why}; make this change in Excel`;
  }
  let depth = 0;
  /** the functions whose brackets enclose the place read, innermost last ('' for a bracket alone) */
  const calls: string[] = [];
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      const quote = ch;
      for (i++; i < formula.length; i++)
        if (formula[i] === quote) {
          if (formula[i + 1] !== quote) break;
          i++;
        }
      continue;
    }
    if (ch === '[') {
      // a table's columns ([@Amt] is the row's own) or a linked workbook
      let open = 0;
      for (; i < formula.length; i++) {
        if (formula[i] === "'") i++;
        else if (formula[i] === '[') open++;
        else if (formula[i] === ']' && --open === 0) break;
      }
      continue;
    }
    if (ch === '(') {
      depth++;
      calls.push(
        /[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.exec(formula.slice(0, i))?.[0].toUpperCase() ?? '',
      );
    } else if (ch === ')') {
      depth--;
      calls.pop();
    } else if (ch === '@')
      return 'uses @, which Excel stores in a form of its own the engine does not write; make this change in Excel';
    else if (ch === '#') {
      ERROR_LITERAL.lastIndex = i;
      const error = ERROR_LITERAL.exec(formula);
      if (error) {
        i += error[0].length - 1;
        continue;
      }
      return 'uses a spill reference (#), which Excel stores in a form of its own the engine does not write; make this change in Excel';
    } else if (!/[\p{L}\p{N}_.$]/u.test(formula[i - 1] ?? '')) {
      RANGE.lastIndex = i;
      const range = RANGE.exec(formula);
      if (range && !singleCell(range[0])) {
        if (depth === 0)
          return `reads the range ${range[0]} where one value is expected, which Excel now reads as several values (it spills), stored with dynamic-array data the engine does not write: put the range inside a function (=SUM(${range[0]})), or make this change in Excel`;
        // inside a function, a range an operator works on: Excel now works on each of its
        // values, where a formula stored as a plain one takes the value in the formula's own row
        // or column; SUMPRODUCT works on each in either
        if (!calls.includes('SUMPRODUCT') && operatedOn(formula, i, i + range[0].length))
          return `works on each value of the range ${range[0]} (${formula
            .slice(0, i + range[0].length)
            .trim()
            .slice(
              -24,
            )}…), which Excel now stores with dynamic-array data the engine does not write: use SUMPRODUCT, or make this change in Excel`;
      }
      if (range) i += range[0].length - 1;
    }
  }
  return undefined;
}

/** An operator that works on values: arithmetic, joining, comparing. */
const OPERATOR = /[-+*/^&=<>%]/;

/**
 * Whether the range written at start..end is an operand of an operator: the
 * first character past it, or the last before it (past its sheet's name).
 */
function operatedOn(formula: string, start: number, end: number): boolean {
  const after = formula.slice(end).trimStart()[0];
  let at = start - 1;
  if (formula[at] === '!') {
    at--;
    if (formula[at] === "'") {
      for (at--; at >= 0; at--)
        if (formula[at] === "'") {
          if (formula[at - 1] !== "'") break;
          at--;
        }
      at--;
    } else while (at >= 0 && /[\p{L}\p{N}_.\\]/u.test(formula[at])) at--;
  }
  const before = formula
    .slice(0, at + 1)
    .trimEnd()
    .at(-1);
  return OPERATOR.test(after ?? '') || OPERATOR.test(before ?? '');
}

/** Whether a range is one cell written as two (A1:A1). */
function singleCell(range: string): boolean {
  const [from, to] = range.replace(/\$/g, '').toUpperCase().split(':');
  return from === to && /\d/.test(from);
}

/**
 * A whole number, a space and a fraction (1 1/2, -2 3/4, 0 1/8) as the number
 * it is, as Excel stores it, with a fraction format for a cell that has none
 * (`# ?/?`, or `# ??/??` for a denominator of two digits); undefined when it
 * is not one, or its denominator is 0 (Excel keeps that as text).
 */
function mixedFraction(text: string): { value: number; format: string } | undefined {
  const match = MIXED_FRACTION.exec(text);
  if (!match) return undefined;
  const [, sign, whole, numerator, denominator] = match;
  if (Number(denominator) === 0) return undefined;
  const magnitude = Number(whole) + Number(numerator) / Number(denominator);
  const value = (sign === '-' ? -magnitude : magnitude) || 0;
  return { value, format: FRACTION_FORMATS[String(Number(denominator)).length - 1] };
}

/**
 * A typed time, alone (a fraction of a day, as Excel stores it, the same in
 * either date system) or after a date (the day and the time, a date value,
 * which the writer counts in the workbook's date system), with the format it
 * reads as; or a refusal saying what to type; 'text' for a date-and-time whose
 * day is no day of the calendar, as a date alone; undefined when it is no time.
 */
function typedTime(
  text: string,
): { value: CellValue; format: string } | 'text' | string | undefined {
  const shown = `“${text}”`;
  if (/:|^\d.*Z$/i.test(text) && ZONED.test(text))
    return `${shown} has a time zone or an offset, which a cell does not keep: type the time as the cell should show it, without the zone (as 9:30 or 2024-03-04 09:30)`;
  const alone = TIME.exec(text);
  if (alone) {
    const clock = clockOf(text, alone.slice(1));
    return typeof clock === 'string'
      ? clock
      : { value: clock.seconds / SECONDS_PER_DAY, format: clock.format };
  }
  const dated = ISO_DATE_T_TIME.exec(text) ?? DATE_AND_TIME.exec(text);
  if (!dated) return undefined;
  const day = typedDate(dated[1].trim());
  if (day === undefined) return undefined;
  if (day === 'text' || typeof day === 'string') return day;
  const clock = clockOf(text, dated.slice(3));
  if (typeof clock === 'string') return clock;
  const at = new Date(Date.parse(day.date) + Math.round(clock.seconds * 1000));
  return { value: { date: at.toISOString() }, format: `${TYPED_DATE_FORMAT} ${clock.format}` };
}

/** A clock's seconds from midnight and the format it reads as, or why it is no time. */
function clockOf(
  text: string,
  [hours, minutes, seconds, fraction, half]: Array<string | undefined>,
): { seconds: number; format: string } | string {
  const shown = `“${text}”`;
  if (fraction !== undefined && fraction.length > MOST_SECOND_DIGITS)
    return `${shown} has more than three digits after the seconds, and a cell keeps a time to the thousandth of a second: type at most three (9:30:15.250)`;
  let h = Number(hours);
  const [m, sec] = [Number(minutes), Number(seconds ?? 0)];
  const pm = half?.toLowerCase() === 'p';
  const hoursOk = half ? h >= 1 && h <= 12 : h <= 23;
  if (!hoursOk || m > 59 || sec > 59)
    return `${shown} is not a time: hours run from 0 to 23 (from 1 to 12 with AM or PM), minutes and seconds from 0 to 59; type ${TYPED_FORMS.split('; ')[2]}`;
  if (half) h = (h % 12) + (pm ? 12 : 0);
  const format =
    (fraction !== undefined ? 'h:mm:ss.000' : seconds !== undefined ? 'h:mm:ss' : 'h:mm') +
    (half ? ' AM/PM' : '');
  return { seconds: h * 3600 + m * 60 + sec + Number(`0.${fraction ?? 0}`), format };
}

/** A typed number in the grammar's form (TYPED_NUMBER), or why it is refused (past Excel's largest). */
function typedNumber(text: string): { value: number; cut?: string } | string | undefined {
  // $-5 is -$5: the sign after the dollar sign reads one way too
  const match = TYPED_NUMBER.exec(text.replace(/^\$([+-])/, (_, sign: string) => `${sign}$`));
  if (!match) return undefined;
  const [, sign, signed, bracketed, percent] = match;
  const unsigned = (signed ?? bracketed).replace(/[$,]/g, '');
  // digits before any exponent: "$", "." and "e5" are no numbers
  if (!/\d/.test(unsigned.split(/[eE]/)[0])) return undefined;
  const kept = fifteenDigits(unsigned);
  const magnitude = parseFloat(kept);
  if (!Number.isFinite(magnitude))
    return `“${text}” is beyond the largest number Excel holds, 1.79769313486232E+308 either side of 0`;
  const negative = sign === '-' || bracketed !== undefined;
  // -0 is 0, as Excel stores it
  const value = (negative ? -magnitude : magnitude) / (percent ? 100 : 1) || 0;
  return kept === unsigned ? { value } : { value, cut: String(value) };
}

/**
 * A typed number's digits as Excel keeps them: the first 15 significant
 * digits, zeros in place of the rest (1234567890123456789 is
 * 1234567890123450000), the text unchanged when there are no more.
 */
function fifteenDigits(text: string): string {
  const match = /^(-?)(\d*)(?:\.(\d*))?((?:[eE][+-]?\d+)?)$/.exec(text);
  if (!match) return text;
  const [, sign, whole, fraction = '', exponent] = match;
  const all = whole + fraction;
  const first = all.search(/[1-9]/);
  if (first < 0 || /^0*$/.test(all.slice(first + 15))) return text;
  const kept = all.slice(0, first + 15).padEnd(all.length, '0');
  const keptFraction = kept.slice(whole.length).replace(/0+$/, '');
  return `${sign}${kept.slice(0, whole.length) || '0'}${keptFraction ? `.${keptFraction}` : ''}${exponent}`;
}

/** A calendar date, or null when there is no such day (the 30th of February): never rolled over. */
function utcDate(year: number, month: number, day: number): { date: string } | null {
  if (year < 1900 || year > 9999 || month < 1 || month > 12 || day < 1) return null;
  const date = new Date(Date.UTC(year, month - 1, day));
  if (date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return null;
  return { date: date.toISOString() };
}

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

/** A month's number from its name or its first three letters (Sept too), or 0. */
function monthNamed(name: string): number {
  const lower = name.toLowerCase();
  const full = [
    'january',
    'february',
    'march',
    'april',
    'may',
    'june',
    'july',
    'august',
    'september',
    'october',
    'november',
    'december',
  ];
  const index = full.indexOf(lower);
  if (index >= 0) return index + 1;
  if (lower === 'sept') return 9;
  return MONTHS.indexOf(lower) + 1;
}

const isoOf = (date: { date: string }): string => date.date.slice(0, 10);

/**
 * What a typed text is as a date: the date; 'text' when it is written like a
 * date but is no day of the calendar (it stays the text typed); a reason to
 * refuse when it is a day two ways (3/4/2024); undefined when it is not
 * written like a date at all.
 *
 * - the year first: ISO, 2024-12-31, or 2024/12/31;
 * - with a month name: 31 Dec 2024, 31-Dec-2024, Dec 31 2024, December 31, 2024;
 * - numbers with / . or - between, the year last: a date only when exactly one
 *   reading, day first or month first, is a day of the calendar.
 */
function typedDate(text: string): { date: string } | 'text' | string | undefined {
  // the year first reads one way, with - or / between (2024-03-04, 2024/03/04)
  const iso = /^(\d{4})([-/])(\d{1,2})\2(\d{1,2})$/.exec(text);
  if (iso) return utcDate(+iso[1], +iso[3], +iso[4]) ?? 'text';
  const dayFirst = /^(\d{1,2})[\s-]+([A-Za-z]{3,9})\.?[\s,-]+(\d{4})$/.exec(text);
  const monthFirst = /^([A-Za-z]{3,9})\.?\s+(\d{1,2}),?\s+(\d{4})$/.exec(text);
  const named = dayFirst
    ? { day: +dayFirst[1], month: dayFirst[2], year: +dayFirst[3] }
    : monthFirst
      ? { day: +monthFirst[2], month: monthFirst[1], year: +monthFirst[3] }
      : undefined;
  if (named) {
    const month = monthNamed(named.month);
    if (!month) return undefined;
    return utcDate(named.year, month, named.day) ?? 'text';
  }
  const numeric = /^(\d{1,2})([/.-])(\d{1,2})\2(\d{4})$/.exec(text);
  if (!numeric) return undefined;
  const [a, b, year] = [+numeric[1], +numeric[3], +numeric[4]];
  const monthFirstDate = utcDate(year, a, b);
  const dayFirstDate = utcDate(year, b, a);
  if (monthFirstDate && dayFirstDate && isoOf(monthFirstDate) !== isoOf(dayFirstDate))
    return `“${text}” could be ${isoOf(monthFirstDate)} or ${isoOf(dayFirstDate)}, and a date is not guessed: type it as ${isoOf(monthFirstDate)} or ${isoOf(dayFirstDate)}`;
  return monthFirstDate ?? dayFirstDate ?? 'text';
}
