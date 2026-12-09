/**
 * Helpers for building the seed workbooks with ExcelJS: the house style an analyst would use (navy
 * headers, inputs in blue, shaded section rows, ruled totals), the number formats, and a seeded
 * random generator so every run builds identical files.
 */
import type ExcelJS from 'exceljs';
import { recalcXlsx } from '../../src/engine';

// Colours, as Excel ARGB.
export const NAVY = 'FF1F2A44';
/** Modelling convention: typed inputs in blue, formulas in black. */
const INPUT_BLUE = 'FF1F4FD1';
const SECTION_FILL = 'FFEFF2F7';
export const GREY_TEXT = 'FF6B7280';
export const WHITE = 'FFFFFFFF';
const TOTAL_RULE = 'FF9CA3AF';

// Number formats, as Excel stores them.
export const USD = '"$"#,##0_);("$"#,##0)';
export const USD2 = '"$"#,##0.00_);("$"#,##0.00)';
export const PCT1 = '0.0%';
export const PCT2 = '0.00%';
export const MULT = '0.00"x"';
export const NUM = '#,##0';
export const NUM1 = '#,##0.0';
export const DATE = 'mmm d, yyyy';
export const MONTH = 'mmm yy';

/** A value to write into a cell; text starting with "=" is written as a formula. */
export type CellInput = string | number | Date | null;

export interface CellStyle {
  /** Excel number format */
  fmt?: string;
  /** an input: blue text */
  input?: boolean;
  bold?: boolean;
  italic?: boolean;
  /** background, as ARGB */
  fill?: string;
  /** text colour, as ARGB (overrides `input`) */
  color?: string;
  align?: 'left' | 'right' | 'center';
}

function writeCell(cell: ExcelJS.Cell, value: CellInput, style: CellStyle): void {
  if (typeof value === 'string' && value.startsWith('=')) {
    cell.value = { formula: value.slice(1) } as ExcelJS.CellFormulaValue;
  } else {
    cell.value = value;
  }
  if (style.fmt) cell.numFmt = style.fmt;
  const font: Partial<ExcelJS.Font> = {};
  if (style.input) font.color = { argb: INPUT_BLUE };
  if (style.color) font.color = { argb: style.color };
  if (style.bold) font.bold = true;
  if (style.italic) font.italic = true;
  if (Object.keys(font).length > 0) cell.font = font;
  if (style.fill) cell.fill = solidFill(style.fill);
  if (style.align) cell.alignment = { horizontal: style.align };
}

/** Writes a value or formula, with its style, into the cell at a row and column (1-based). */
export function put(
  ws: ExcelJS.Worksheet,
  row: number,
  col: number,
  value: CellInput,
  style: CellStyle = {},
): void {
  writeCell(ws.getCell(row, col), value, style);
}

/** Writes a value or formula, with its style, into the cell at an A1 address. */
export function putAt(
  ws: ExcelJS.Worksheet,
  address: string,
  value: CellInput,
  style: CellStyle = {},
): void {
  writeCell(ws.getCell(address), value, style);
}

function solidFill(argb: string): ExcelJS.Fill {
  return { type: 'pattern', pattern: 'solid', fgColor: { argb } };
}

/** The sheet title in A1 and a grey subtitle in A2. */
export function title(ws: ExcelJS.Worksheet, text: string, subtitle: string): void {
  put(ws, 1, 1, text);
  ws.getCell(1, 1).font = { bold: true, size: 14, color: { argb: NAVY } };
  put(ws, 2, 1, subtitle, { italic: true, color: GREY_TEXT });
}

/** A shaded section heading across the first `width` columns. */
export function section(ws: ExcelJS.Worksheet, row: number, text: string, width: number): void {
  put(ws, row, 1, text);
  for (let col = 1; col <= width; col++) {
    const cell = ws.getCell(row, col);
    cell.fill = solidFill(SECTION_FILL);
    cell.font = { bold: true, color: { argb: NAVY } };
  }
}

/**
 * A row of column headings in white on navy. The first heading of a table that starts in column A
 * is left-aligned, the rest right-aligned over their numbers; numeric headings get `fmt`.
 */
export function header(
  ws: ExcelJS.Worksheet,
  row: number,
  labels: (string | number)[],
  startCol = 1,
  fmt?: string,
): void {
  labels.forEach((label, i) => {
    const cell = ws.getCell(row, startCol + i);
    cell.value = label;
    cell.font = { bold: true, color: { argb: WHITE } };
    cell.fill = solidFill(NAVY);
    cell.alignment = { horizontal: i === 0 && startCol === 1 ? 'left' : 'right' };
    if (fmt && typeof label === 'number') cell.numFmt = fmt;
  });
}

/** Bold text and a thin rule above the first `width` cells of a total row. */
export function totalRow(ws: ExcelJS.Worksheet, row: number, width: number): void {
  for (let col = 1; col <= width; col++) {
    const cell = ws.getCell(row, col);
    cell.font = { ...cell.font, bold: true };
    cell.border = { top: { style: 'thin', color: { argb: TOTAL_RULE } } };
  }
}

/** Changes the style of a rectangle of cells, keeping the rest of their style (formatting-only edits). */
export function restyle(
  ws: ExcelJS.Worksheet,
  top: number,
  left: number,
  bottom: number,
  right: number,
  change: { bold?: boolean; fill?: string; color?: string; fmt?: string },
): void {
  for (let row = top; row <= bottom; row++) {
    for (let col = left; col <= right; col++) {
      const cell = ws.getCell(row, col);
      if (change.bold !== undefined || change.color) {
        const font: Partial<ExcelJS.Font> = { ...cell.font };
        if (change.bold !== undefined) font.bold = change.bold;
        if (change.color) font.color = { argb: change.color };
        cell.font = font;
      }
      if (change.fill) cell.fill = solidFill(change.fill);
      if (change.fmt) cell.numFmt = change.fmt;
    }
  }
}

/** A date at midnight UTC, so the serial number Excel stores does not depend on the time zone. */
export function utcDate(year: number, month: number, day: number): Date {
  return new Date(Date.UTC(year, month - 1, day));
}

/** 2^32: scales a 32-bit unsigned integer into [0, 1). */
const UINT32_RANGE = 4294967296;

/**
 * Deterministic pseudo-random numbers in [0, 1) (the mulberry32 generator), so every seed run
 * builds identical files.
 */
export function seededRandom(seed: number): () => number {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let t = state;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / UINT32_RANGE;
  };
}

/**
 * The workbook as .xlsx bytes, with every formula's result calculated. ExcelJS writes formulas
 * without results; the engine fills them in, as Excel would on save, so previews show numbers.
 */
export async function calculatedXlsx(wb: ExcelJS.Workbook): Promise<Buffer> {
  const written = Buffer.from((await wb.xlsx.writeBuffer()) as ArrayBuffer);
  return recalcXlsx(written);
}
