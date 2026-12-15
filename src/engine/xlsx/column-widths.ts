/**
 * A sheet's column widths as its part writes them, in runs. The model's
 * `colWidths` come from ExcelJS, which is given a copy whose column spans
 * are clipped to the last column the cells reach (size-check.ts: a span to
 * column XFD would make it build 16,384 columns). So a width on a column
 * past the cells was not in the model, and a change to it compared as no
 * change (round 11: column E's width 10 → 40 beside one cell in A1); a
 * sheet whose cells were all deleted had no widths at all, and its columns
 * looked deleted. Read here from the part itself, kept as runs (a span to
 * XFD costs one entry), for the comparison of widths (also-different.ts)
 * and the alignment's sign that a column stayed (align.ts).
 *
 * Kept beside the model, not on it: a model derived by spreading has none
 * and falls back to `colWidths`.
 */
import { attributesOf } from '../common/xml';
import { MAX_COL } from './a1';
import type { SheetModel } from './types';

/** first column, last column, width (1-based, as `<col min max width>`) */
export type WidthRun = [number, number, number];

const runsOf = new WeakMap<SheetModel, WidthRun[]>();

/** The widths a sheet part's `<cols>` writes, in runs; columns without a width are left out. */
export function widthRunsOf(xml: string): WidthRun[] {
  const cols = /<(?:\w+:)?cols\b[^>]*>([\s\S]*?)<\/(?:\w+:)?cols>/.exec(xml)?.[1] ?? '';
  const out: WidthRun[] = [];
  for (const match of cols.matchAll(/<(?:\w+:)?col\b[^>]*>/g)) {
    const { min, max, width } = attributesOf(match[0]);
    const [first, last, wide] = [Number(min), Math.min(Number(max), MAX_COL), Number(width)];
    if (Number.isInteger(first) && Number.isInteger(last) && first >= 1 && last >= first)
      if (width !== undefined && Number.isFinite(wide)) out.push([first, last, wide]);
  }
  return out;
}

/** Keeps the widths read from a sheet's part beside its model. */
export function keepWidthRuns(sheet: SheetModel, runs: WidthRun[]): void {
  runsOf.set(sheet, runs);
}

/**
 * Whether two sheets' widths can be compared as their parts write them: both
 * read from a file. A model the engine derived (a merge's) has the model's
 * widths only, clipped as ExcelJS read them, so it is compared with the
 * other on the model's widths too: the same reading on both sides.
 */
export function bothRead(a: SheetModel, b: SheetModel): boolean {
  return runsOf.has(a) && runsOf.has(b);
}

/** The sheet's widths in runs: its part's when read with it and `asWritten`, else the model's, one run a column. */
export function widthRuns(sheet: SheetModel, asWritten = true): WidthRun[] {
  const read = asWritten ? runsOf.get(sheet) : undefined;
  if (read) return read;
  return Object.entries(sheet.colWidths ?? {}).map(([c, width]): WidthRun => [
    Number(c),
    Number(c),
    width,
  ]);
}

/** Column `c`'s width (1-based), when the sheet writes one. */
export function widthAt(sheet: SheetModel, c: number, asWritten = true): number | undefined {
  const read = asWritten ? runsOf.get(sheet) : undefined;
  if (!read) return sheet.colWidths?.[c];
  // the last definition over a column is the one that holds
  for (let i = read.length - 1; i >= 0; i--)
    if (read[i][0] <= c && c <= read[i][1]) return read[i][2];
  return undefined;
}
