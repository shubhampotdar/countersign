import ExcelJS from 'exceljs';
import { recalcXlsx } from '../src/engine/xlsx/write';
import { parseXlsx } from '../src/engine/xlsx/parse';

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
        cell.value = typeof v === 'string' && v.startsWith('=') ? { formula: v.slice(1) } as ExcelJS.CellFormulaValue : v;
        const fmt = numFmts[`${name}!${cell.address}`];
        if (fmt) cell.numFmt = fmt;
      }),
    );
    ws.getRow(1).font = { bold: true };
  }
  const raw = Buffer.from((await wb.xlsx.writeBuffer()) as ArrayBuffer);
  return recalcXlsx(raw);
}

export async function model(spec: Spec) {
  return parseXlsx(await makeXlsx(spec));
}
