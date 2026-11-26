import SSF from 'ssf';
import type { CellModel, CellValue } from './types';

const EXCEL_EPOCH = Date.UTC(1899, 11, 30);

export function dateToSerial(d: Date): number {
  return (d.getTime() - EXCEL_EPOCH) / 86400000;
}
export function serialToDate(n: number): Date {
  return new Date(EXCEL_EPOCH + Math.round(n * 86400000));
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
  const na = numericValue(a), nb = numericValue(b);
  if (na !== null && nb !== null) {
    const diff = Math.abs(na - nb);
    return diff <= 1e-9 * Math.max(1, Math.abs(na), Math.abs(nb));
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
  const fmt = numFmt && numFmt !== 'General' ? numFmt : undefined;
  try {
    if (fmt) return SSF.format(fmt, n).trim();
  } catch {
    /* fall through */
  }
  if (typeof v === 'object' && 'date' in v) return v.date.slice(0, 10);
  if (Number.isInteger(n)) return String(n);
  return String(Math.round(n * 1e6) / 1e6);
}

/** What a user typed in a cell editor -> formula or typed constant. */
export function parseUserInput(input: string): { formula?: string; value: CellValue } {
  const s = input.trim();
  if (s.startsWith('=') && s.length > 1) return { formula: s.slice(1), value: null };
  if (s === '') return { value: null };
  if (input.startsWith("'")) return { value: input.slice(1) }; // Excel convention: leading apostrophe = text
  if (/^(true|false)$/i.test(s)) return { value: s.toUpperCase() === 'TRUE' };
  const iso = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (iso) return { value: { date: new Date(Date.UTC(+iso[1], +iso[2] - 1, +iso[3])).toISOString() } };
  const us = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s);
  if (us) return { value: { date: new Date(Date.UTC(+us[3], +us[1] - 1, +us[2])).toISOString() } };
  const pct = /^(-?[\d,]*\.?\d+)\s*%$/.exec(s);
  if (pct) return { value: parseFloat(pct[1].replace(/,/g, '')) / 100 };
  const num = /^\(?-?\$?\s*[\d,]*\.?\d+(?:[eE][+-]?\d+)?\)?$/.exec(s);
  if (num) {
    let t = s.replace(/[$,\s]/g, '');
    let neg = false;
    if (t.startsWith('(') && t.endsWith(')')) { neg = true; t = t.slice(1, -1); }
    const n = parseFloat(t);
    if (!Number.isNaN(n)) return { value: neg ? -n : n };
  }
  return { value: s };
}

/** Comparable "content" of a cell for diff/merge decisions: formula (canonical) or constant. */
export function contentEqual(a: CellModel | undefined, b: CellModel | undefined, fa?: string, fb?: string): boolean {
  const aEmpty = !a || (!a.formula && (a.value === null || a.value === ''));
  const bEmpty = !b || (!b.formula && (b.value === null || b.value === ''));
  if (aEmpty || bEmpty) return aEmpty && bEmpty;
  if (a!.formula || b!.formula) {
    if (!a!.formula || !b!.formula) return false;
    return (fa ?? a!.formula) === (fb ?? b!.formula);
  }
  return valuesEqual(a!.value, b!.value);
}
