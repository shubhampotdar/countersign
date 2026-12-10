/**
 * Cell values: dates as Excel serial numbers, equality with a tolerance,
 * display text through the cell's number format, and what a person typed
 * into a cell editor.
 */
import SSF from 'ssf';
import type { CellValue } from './types';

/** Day zero of Excel's 1900 date system (it counts the fictional 29 Feb 1900, hence the 30th). */
const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
const MS_PER_DAY = 86_400_000;

/**
 * Two numbers closer than this, relative to their size, are equal. Excel and
 * HyperFormula round the last binary digits of a long calculation differently.
 */
export const RELATIVE_TOLERANCE = 1e-9;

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

/** Equality of cell values with a small numeric tolerance (Excel vs. our recalculation). */
export function valuesEqual(a: CellValue, b: CellValue): boolean {
  if (a === b) return true;
  const numberA = numericValue(a);
  const numberB = numericValue(b);
  if (numberA !== null && numberB !== null) {
    const scale = Math.max(1, Math.abs(numberA), Math.abs(numberB));
    return Math.abs(numberA - numberB) <= RELATIVE_TOLERANCE * scale;
  }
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

/** What a user typed in a cell editor -> formula or typed constant. */
export function parseUserInput(input: string): { formula?: string; value: CellValue } {
  const trimmed = input.trim();
  if (trimmed.startsWith('=') && trimmed.length > 1)
    return { formula: trimmed.slice(1), value: null };
  if (trimmed === '') return { value: null };
  // Excel's convention: a leading apostrophe makes the rest text
  if (input.startsWith("'")) return { value: input.slice(1) };
  if (/^(true|false)$/i.test(trimmed)) return { value: trimmed.toUpperCase() === 'TRUE' };
  const iso = /^(\d{4})-(\d{2})-(\d{2})$/.exec(trimmed);
  if (iso) return { value: utcDate(+iso[1], +iso[2], +iso[3]) };
  const us = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(trimmed);
  if (us) return { value: utcDate(+us[3], +us[1], +us[2]) };
  const percent = /^(-?[\d,]*\.?\d+)\s*%$/.exec(trimmed);
  if (percent) return { value: parseFloat(percent[1].replace(/,/g, '')) / 100 };
  const amount = /^\(?-?\$?\s*[\d,]*\.?\d+(?:[eE][+-]?\d+)?\)?$/.exec(trimmed);
  if (amount) {
    let digits = trimmed.replace(/[$,\s]/g, '');
    // accounting style: (1,200) is -1200
    const negative = digits.startsWith('(') && digits.endsWith(')');
    if (negative) digits = digits.slice(1, -1);
    const n = parseFloat(digits);
    if (!Number.isNaN(n)) return { value: negative ? -n : n };
  }
  return { value: trimmed };
}

function utcDate(year: number, month: number, day: number): { date: string } {
  return { date: new Date(Date.UTC(year, month - 1, day)).toISOString() };
}
