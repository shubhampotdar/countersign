/**
 * Cell values: dates as Excel serial numbers, equality (exact for constants,
 * at Excel's 15 significant digits for a formula's value),
 * display text through the cell's number format, and what a person typed
 * into a cell editor.
 */
import SSF from 'ssf';
import { excelDigits } from './excel-rounding';
import type { CellValue } from './types';

/** Day zero of Excel's 1900 date system (it counts the fictional 29 Feb 1900, hence the 30th). */
const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
const MS_PER_DAY = 86_400_000;

/** Decimals shown for a number without a format: enough for rates, short enough to read. */
const UNFORMATTED_PRECISION = 1e6;

/** Days from 1900's day 0 to 1904's: the difference between a date's serial number in the two systems. */
export const DAYS_1900_TO_1904 = 1462;

/** A date's serial number, in the 1904 system when `date1904` (a workbook saved that way). */
export function dateToSerial(d: Date, date1904 = false): number {
  return (d.getTime() - EXCEL_EPOCH) / MS_PER_DAY - (date1904 ? DAYS_1900_TO_1904 : 0);
}

export function serialToDate(n: number): Date {
  return new Date(EXCEL_EPOCH + Math.round(n * MS_PER_DAY));
}

/** Numeric view of a value (dates become serial numbers). */
export function numericValue(v: CellValue): number | null {
  if (typeof v === 'number') return v;
  if (v && typeof v === 'object' && 'date' in v) return dateToSerial(new Date(v.date));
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

/** A typed value's number format: a date keeps a date format, and gets one where the cell had none. */
export function typedFormat(value: CellValue, numFmt: string | undefined): string | undefined {
  const isDate = !!value && typeof value === 'object' && 'date' in value;
  if (!isDate || (numFmt && SSF.is_date(numFmt))) return numFmt;
  return TYPED_DATE_FORMAT;
}

/**
 * What a user typed in a cell editor -> formula or typed constant. A date is
 * never guessed: when a typed date could be read two ways, `refused` says why
 * and gives the ISO form of each, and the caller refuses the edit.
 */
export function parseUserInput(input: string): {
  formula?: string;
  value: CellValue;
  refused?: string;
  /** the number stored, when it kept only the first 15 of the significant digits typed, as Excel does */
  cut?: string;
} {
  const trimmed = input.trim();
  if (trimmed.startsWith('=') && trimmed.length > 1)
    return { formula: trimmed.slice(1), value: null };
  if (trimmed === '') return { value: null };
  // Excel's convention: a leading apostrophe makes the rest text
  if (input.startsWith("'")) return { value: input.slice(1) };
  if (/^(true|false)$/i.test(trimmed)) return { value: trimmed.toUpperCase() === 'TRUE' };
  const date = typedDate(trimmed);
  if (date === 'text') return { value: trimmed };
  if (typeof date === 'string') return { value: null, refused: date };
  if (date) return { value: date };
  const percent = /^(-?[\d,]*\.?\d+)\s*%$/.exec(trimmed);
  if (percent) return { value: parseFloat(percent[1].replace(/,/g, '')) / 100 };
  const amount = /^\(?-?\$?\s*[\d,]*\.?\d+(?:[eE][+-]?\d+)?\)?$/.exec(trimmed);
  if (amount) {
    let digits = trimmed.replace(/[$,\s]/g, '');
    // accounting style: (1,200) is -1200
    const negative = digits.startsWith('(') && digits.endsWith(')');
    if (negative) digits = digits.slice(1, -1);
    const kept = fifteenDigits(digits);
    const n = parseFloat(kept);
    if (Number.isNaN(n)) return { value: trimmed };
    const value = negative ? -n : n;
    return kept === digits ? { value } : { value, cut: String(value) };
  }
  return { value: trimmed };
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
 * - ISO, 2024-12-31;
 * - with a month name: 31 Dec 2024, 31-Dec-2024, Dec 31 2024, December 31, 2024;
 * - numbers with / . or - between, the year last: a date only when exactly one
 *   reading, day first or month first, is a day of the calendar.
 */
function typedDate(text: string): { date: string } | 'text' | string | undefined {
  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(text);
  if (iso) return utcDate(+iso[1], +iso[2], +iso[3]) ?? 'text';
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
