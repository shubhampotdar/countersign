/**
 * A sheet the draft added is written by the patch writer: its part brought
 * into Main's file with the draft's formats as Main's style indexes, its
 * strings, row heights and column widths, while every part of Main's that
 * the merge did not change stays byte for byte. A sheet added with parts of
 * its own (here a note) still goes to the rebuild, which says why.
 */
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { validatePackage } from '../../src/engine/common/validate';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { packageFormat } from '../../src/engine/xlsx/cell-format';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { makeXlsx } from '../helpers';

/** The draft: base with a sheet “Notes” added, styled, with strings, a date and a formula. */
async function withNotes(base: Buffer, note = false): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(base as unknown as ExcelJS.Buffer);
  const ws = wb.addWorksheet('Notes');
  ws.getCell('A1').value = 'Heading';
  ws.getCell('A1').font = { bold: true, color: { argb: 'FFC00000' } };
  ws.getCell('A2').value = 'Rent';
  ws.getCell('B2').value = { formula: 'Alpha!B1*2' } as ExcelJS.CellFormulaValue;
  ws.getCell('A3').value = new Date(Date.UTC(2026, 11, 1));
  ws.getCell('A3').numFmt = 'yyyy-mm-dd';
  ws.getCell('C4').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
  ws.getRow(1).height = 30;
  ws.getColumn(1).width = 24;
  if (note) ws.getCell('A2').note = 'Paid monthly';
  return Buffer.from((await wb.xlsx.writeBuffer()) as ArrayBuffer);
}

async function filesFor(note = false) {
  const base = await makeXlsx({ Alpha: [['a', 1]], Beta: [['Rent', 2]] });
  const main = (
    await applyEditsDetailed(base, [{ kind: 'set', sheet: 'Alpha', addr: 'B1', input: '10' }])
  ).buffer;
  return { base, main, branch: await withNotes(base, note) };
}

async function mergedOf(files: { base: Buffer; main: Buffer; branch: Buffer }) {
  const [b, m, d] = await Promise.all(
    [files.base, files.main, files.branch].map((file) => parseXlsx(file)),
  );
  return { merged: xlsxEngine.merge(b, m, d, {}), draft: d };
}

describe('a sheet the draft added', () => {
  it('is written by patching Main’s file, with the sheet as the draft has it', async () => {
    const files = await filesFor();
    const { merged, draft } = await mergedOf(files);
    expect(merged.unresolved).toEqual([]);
    const written = await merged.write(files);
    expect(written.writer).toBe('patch');
    const read = await parseXlsx(written.buffer);
    expect(read.sheets.map((sheet) => sheet.name)).toEqual(['Alpha', 'Beta', 'Notes']);
    expect(read.sheets[0].cells['1:2']?.value).toBe(10);
    const notes = read.sheets[2];
    // the merge's cells: the draft's, its formula recalculated with Main's edit (10 * 2)
    const drafted = merged.model.sheets[2];
    for (const key of ['1:1', '2:1', '2:2', '3:1', '4:3'])
      expect([key, notes.cells[key]]).toEqual([key, drafted.cells[key]]);
    expect(notes.cells['2:2']).toMatchObject({ formula: 'Alpha!B1*2', value: 20 });
    // the formats, whole, as each file has them (font, fill, number format)
    for (const [r, c] of [
      [1, 1],
      [3, 1],
      [4, 3],
    ] as const)
      expect(packageFormat(notes, r, c)).toEqual(packageFormat(draft.sheets[2], r, c));
    expect(packageFormat(notes, 1, 1)).toMatch(/C00000/);
    expect(merged.selfCheck(read).residue).toEqual([]);
    // Main's parts the merge did not change, byte for byte (the draft, written by ExcelJS, changed
    // every sheet's page setup, which the merge carries)
    const [mainZip, outZip] = await Promise.all(
      [files.main, written.buffer].map((file) => JSZip.loadAsync(file)),
    );
    const theme = await mainZip.file('xl/theme/theme1.xml')?.async('string');
    expect(await outZip.file('xl/theme/theme1.xml')?.async('string')).toBe(theme);
    // its row height and column width, and only Main's tab selected
    const added = (await outZip.file('xl/worksheets/sheet3.xml')?.async('string')) ?? '';
    expect(added).toMatch(/<row r="1"[^>]*ht="30"/);
    expect(added).toMatch(/<col [^>]*width="24/);
    expect(added).not.toMatch(/tabSelected/);
    const before = new Set(validatePackage(files.main).map((p) => p.message));
    expect(validatePackage(written.buffer).filter((p) => !before.has(p.message))).toEqual([]);
  });

  it('with a note of its own goes to the rebuild, which says why', async () => {
    const files = await filesFor(true);
    const { merged } = await mergedOf(files);
    const written = await merged.write(files);
    expect(written.writer).toBe('rebuild');
    expect(written.reason).toMatch(/“Notes” the draft added has parts of its own/);
  });
});
