/** Shared test helpers: workbooks built from a grid spec, and narrowing for values a test expects. */
import ExcelJS from 'exceljs';
import { parseXlsx } from '../src/engine/xlsx/parse';
import type { SheetModel, WorkbookModel } from '../src/engine/xlsx/types';
import { recalcXlsx } from '../src/engine/xlsx/write';

export type Spec = Record<string, (string | number | boolean | null)[][]>;

/** Build a real .xlsx from a grid spec. Strings starting with "=" are formulas. */
export async function makeXlsx(spec: Spec, numFmts: Record<string, string> = {}): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  for (const [name, rows] of Object.entries(spec)) {
    const ws = wb.addWorksheet(name);
    rows.forEach((row, r) =>
      row.forEach((v, c) => {
        if (v === null || v === undefined) return;
        const cell = ws.getCell(r + 1, c + 1);
        cell.value =
          typeof v === 'string' && v.startsWith('=')
            ? ({ formula: v.slice(1) } as ExcelJS.CellFormulaValue)
            : v;
        const fmt = numFmts[`${name}!${cell.address}`];
        if (fmt) cell.numFmt = fmt;
      }),
    );
    ws.getRow(1).font = { bold: true };
  }
  const raw = Buffer.from((await wb.xlsx.writeBuffer()) as ArrayBuffer);
  return recalcXlsx(raw);
}

export async function model(spec: Spec): Promise<WorkbookModel> {
  return parseXlsx(await makeXlsx(spec));
}

/** The value, or a test failure naming what was missing. */
export function must<T>(value: T | null | undefined, what: string): T {
  if (value === null || value === undefined) throw new Error(`Expected ${what}`);
  return value;
}

/** A sorted copy, for comparing lists whose order does not matter. */
export function sorted(values: Iterable<string>): string[] {
  const copy = [...values];
  copy.sort();
  return copy;
}

/** A sheet of a parsed workbook by name, failing the test when it is not there. */
export function sheetNamed(workbook: WorkbookModel, name: string): SheetModel {
  return must(
    workbook.sheets.find((sheet) => sheet.name === name),
    `a sheet named "${name}"`,
  );
}
