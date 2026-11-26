/** Small helpers for building realistic seed workbooks with ExcelJS. */
import ExcelJS from 'exceljs';

export const NAVY = 'FF1F2A44';
export const INPUT_BLUE = 'FF1F4FD1';
export const SECTION_FILL = 'FFEFF2F7';
export const GREY_TEXT = 'FF6B7280';
export const USD = '"$"#,##0_);("$"#,##0)';
export const USD2 = '"$"#,##0.00_);("$"#,##0.00)';
export const PCT1 = '0.0%';
export const PCT2 = '0.00%';
export const MULT = '0.00"x"';
export const NUM = '#,##0';
export const NUM1 = '#,##0.0';
export const DATE = 'mmm d, yyyy';
export const MONTH = 'mmm yy';

export type V = string | number | Date | null;

export interface PutOpts { fmt?: string; input?: boolean; bold?: boolean; italic?: boolean; fill?: string; color?: string; align?: 'left' | 'right' | 'center' }

export function colL(c: number): string {
  let s = '';
  for (let n = c; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

export function put(ws: ExcelJS.Worksheet, r: number, c: number, v: V, o: PutOpts = {}) {
  const cell = ws.getCell(r, c);
  if (typeof v === 'string' && v.startsWith('=')) cell.value = { formula: v.slice(1) } as ExcelJS.CellFormulaValue;
  else cell.value = v;
  if (o.fmt) cell.numFmt = o.fmt;
  const font: Partial<ExcelJS.Font> = {};
  if (o.input) font.color = { argb: INPUT_BLUE };
  if (o.color) font.color = { argb: o.color };
  if (o.bold) font.bold = true;
  if (o.italic) font.italic = true;
  if (Object.keys(font).length) cell.font = font;
  if (o.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: o.fill } };
  if (o.align) cell.alignment = { horizontal: o.align };
  return cell;
}

export function title(ws: ExcelJS.Worksheet, text: string, sub: string) {
  put(ws, 1, 1, text);
  ws.getCell(1, 1).font = { bold: true, size: 14, color: { argb: NAVY } };
  put(ws, 2, 1, sub, { italic: true, color: GREY_TEXT });
}

export function section(ws: ExcelJS.Worksheet, row: number, text: string, width: number) {
  put(ws, row, 1, text);
  for (let c = 1; c <= width; c++) {
    const cell = ws.getCell(row, c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: SECTION_FILL } };
    cell.font = { bold: true, color: { argb: NAVY } };
  }
}

export function header(ws: ExcelJS.Worksheet, row: number, labels: (string | number)[], startCol = 1, fmt?: string) {
  labels.forEach((h, i) => {
    const c = ws.getCell(row, startCol + i);
    c.value = h;
    c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
    c.alignment = { horizontal: i === 0 && startCol === 1 ? 'left' : 'right' };
    if (fmt && typeof h === 'number') c.numFmt = fmt;
  });
}

export function totalRow(ws: ExcelJS.Worksheet, row: number, width: number) {
  for (let c = 1; c <= width; c++) {
    const cell = ws.getCell(row, c);
    cell.font = { ...(cell.font ?? {}), bold: true };
    cell.border = { top: { style: 'thin', color: { argb: 'FF9CA3AF' } } };
  }
}

/** Apply a style tweak to a rectangular range (used for formatting-only changes). */
export function restyle(ws: ExcelJS.Worksheet, r1: number, c1: number, r2: number, c2: number, s: { bold?: boolean; fill?: string; color?: string; fmt?: string }) {
  for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
    const cell = ws.getCell(r, c);
    if (s.bold !== undefined || s.color) cell.font = { ...(cell.font ?? {}), ...(s.bold !== undefined ? { bold: s.bold } : {}), ...(s.color ? { color: { argb: s.color } } : {}) };
    if (s.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: s.fill } };
    if (s.fmt) cell.numFmt = s.fmt;
  }
}

export const d = (y: number, m: number, day: number) => new Date(Date.UTC(y, m - 1, day));

/** Deterministic pseudo-random numbers so every seed run builds identical files. */
export function prng(seed: number) {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

export async function toBuffer(wb: ExcelJS.Workbook): Promise<Buffer> {
  return Buffer.from((await wb.xlsx.writeBuffer()) as ArrayBuffer);
}
