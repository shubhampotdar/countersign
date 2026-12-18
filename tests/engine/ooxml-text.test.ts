/**
 * SpreadsheetML's _xHHHH_ escapes (ooxml-text.ts): Excel stores a carriage
 * return, and any character XML cannot hold, as _xHHHH_, and an underscore
 * that would start such text as _x005F_. The reader decodes cell values,
 * rich-text runs, formula results and notes, and each writer encodes them
 * again, so a reviewer never sees "_x000D_" and a formula giving CHAR(13)
 * reproduces the text Excel stored (the 200-workbook calibration: 23
 * workbooks' ="Qualification structure, "&…&CHAR(13)&"All industries").
 */
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { decodeOoxmlText, encodeOoxmlText } from '../../src/engine/xlsx/ooxml-text';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { toExcelCellValue } from '../../src/engine/xlsx/rebuild';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { newProblems } from './builders/valid';

describe('the escapes themselves', () => {
  it.each([
    ['a\rb', 'a_x000D_b'],
    ['bell\u0007', 'bell_x0007_'],
    ['tab\tand\nline feed', 'tab\tand\nline feed'],
    ['_x0041_ as typed', '_x005F_x0041_ as typed'],
    ['snake_case_x12', 'snake_case_x12'],
    ['', ''],
  ])('%j is written %j and read back', (text, written) => {
    expect(encodeOoxmlText(text)).toBe(written);
    expect(decodeOoxmlText(written)).toBe(text);
  });

  it('lower-case hex is read too', () => {
    expect(decodeOoxmlText('a_x000d_b')).toBe('a\rb');
  });
});

/** As Excel stores them: A1 a shared string, A2 rich text, B1 a formula's text, C1 its input, a note on A1. */
async function book(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet('S');
  sheet.getCell('A1').value = 'Total_x000D_2024';
  sheet.getCell('A2').value = {
    richText: [{ text: 'Bold_x000D_', font: { bold: true } }, { text: 'plain' }],
  };
  sheet.getCell('A3').value = 'kept _x005F_x0041_ as typed';
  sheet.getCell('C1').value = 1;
  sheet.getCell('B1').value = { formula: '"a"&CHAR(13)&C1', result: 'a_x000D_1' };
  sheet.getCell('A1').note = 'Line one_x000D_Line two';
  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function sheetXml(buffer: Buffer): Promise<string> {
  const part = (await JSZip.loadAsync(buffer)).file('xl/worksheets/sheet1.xml');
  if (!part) throw new Error('no sheet part');
  return part.async('string');
}

describe('read: each text decoded', () => {
  it('shared strings, rich text, a formula’s text and a note', async () => {
    const sheet = (await parseXlsx(await book())).sheets[0];
    expect(sheet.cells['1:1'].value).toBe('Total\r2024');
    expect(sheet.cells['2:1'].value).toBe('Bold\rplain');
    expect(sheet.cells['2:1'].runs?.map((run) => run.text)).toEqual(['Bold\r', 'plain']);
    expect(sheet.cells['3:1'].value).toBe('kept _x0041_ as typed');
    expect(sheet.cells['1:2'].value).toBe('a\r1');
    expect(sheet.notes?.['1:1']).toBe('Line one\rLine two');
  });
});

describe('written: each text encoded, and read back as it was', () => {
  it('a formula giving CHAR(13) reproduces Excel’s text, so an edit computes it, unmarked', async () => {
    const out = await applyEditsDetailed(await book(), [
      { kind: 'set', sheet: 'S', addr: 'C1', input: '2' },
    ]);
    expect(out.notRecalculated ?? []).toEqual([]);
    const read = (await parseXlsx(out.buffer)).sheets[0];
    expect(read.cells['1:2'].value).toBe('a\r2');
    expect(await sheetXml(out.buffer)).toContain('a_x000D_2');
  });

  it('typed text with a carriage return or an escape’s look (patch writer)', async () => {
    const out = await applyEditsDetailed(await book(), [
      { kind: 'set', sheet: 'S', addr: 'D1', input: 'x\ry' },
      { kind: 'set', sheet: 'S', addr: 'E1', input: '_x0041_' },
    ]);
    const read = (await parseXlsx(out.buffer)).sheets[0];
    expect(read.cells['1:4'].value).toBe('x\ry');
    expect(read.cells['1:5'].value).toBe('_x0041_');
    const xml = await sheetXml(out.buffer);
    expect(xml).toContain('x_x000D_y');
    expect(xml).toContain('_x005F_x0041_');
    // the cells no edit touched keep their text
    expect(read.cells['1:1'].value).toBe('Total\r2024');
  });

  it('a merge carrying a note with a carriage return, and rich text', async () => {
    const base = await book();
    const main = (
      await applyEditsDetailed(base, [{ kind: 'set', sheet: 'S', addr: 'C1', input: '5' }])
    ).buffer;
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(base as unknown as ExcelJS.Buffer);
    const sheet = wb.getWorksheet('S');
    if (!sheet) throw new Error('no sheet S');
    sheet.getCell('A1').note = 'Checked_x000D_by finance';
    sheet.getCell('A4').value = {
      richText: [{ text: 'New_x000D_', font: { italic: true } }, { text: 'row' }],
    };
    const branch = Buffer.from(await wb.xlsx.writeBuffer());
    const [b, m, d] = await Promise.all([base, main, branch].map((file) => parseXlsx(file)));
    const merged = xlsxEngine.merge(b, m, d, {});
    expect(merged.unresolved).toEqual([]);
    const written = await merged.write({ base, main, branch });
    const read = (await parseXlsx(written.buffer)).sheets[0];
    expect(read.notes?.['1:1']).toBe('Checked\rby finance');
    expect(read.cells['4:1'].value).toBe('New\rrow');
    expect(read.cells['1:2'].value).toBe('a\r5');
    expect(newProblems(written.buffer, [main, branch], written.notices)).toEqual([]);
  });
});

describe('the rebuild writer (ExcelJS writes text as given)', () => {
  it('a constant, a formula’s text and rich text, written through ExcelJS and read back', async () => {
    const wb = new ExcelJS.Workbook();
    const sheet = wb.addWorksheet('S');
    sheet.getCell('A1').value = toExcelCellValue({ r: 1, c: 1, value: 'x\ry _x0041_' });
    sheet.getCell('B1').value = toExcelCellValue({
      r: 1,
      c: 2,
      formula: '"a"&CHAR(13)',
      value: 'a\r',
    });
    sheet.getCell('C1').value = toExcelCellValue({
      r: 1,
      c: 3,
      value: 'B\rc',
      runs: [{ text: 'B\r', font: { bold: true } }, { text: 'c' }],
    });
    const read = (await parseXlsx(Buffer.from(await wb.xlsx.writeBuffer()))).sheets[0];
    expect(read.cells['1:1'].value).toBe('x\ry _x0041_');
    expect(read.cells['1:2'].value).toBe('a\r');
    expect(read.cells['1:3'].value).toBe('B\rc');
  });
});

/** A book of one shared string and one table, its XML then patched as another writer would have it. */
async function patched(): Promise<Buffer> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('S1');
  sheet.getCell('F1').value = 'lineMARKbreak';
  sheet.addTable({
    name: 'T1',
    ref: 'A1',
    headerRow: true,
    columns: [{ name: 'AreaMARKha' }, { name: 'Count' }],
    rows: [
      [1, 2],
      [3, 4],
    ],
  });
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  for (const path of Object.keys(zip.files).filter((name) =>
    /sharedStrings|tables\/table/.test(name),
  )) {
    const xml = await zip.file(path)?.async('string');
    if (xml !== undefined)
      zip.file(path, xml.replaceAll('MARK', path.includes('table') ? '_x000a_' : '_x000d_'));
  }
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('escapes with small hex letters, and table column names (the twenty-third review, minors 8 and 9)', () => {
  it('a shared string written _x000d_ reads as a carriage return', async () => {
    const model = await parseXlsx(await patched());
    expect(model.sheets[0].cells['1:6']?.value).toBe('line\rbreak');
  });

  it('a table column named with _x000a_ reads with its line break', async () => {
    const model = await parseXlsx(await patched());
    expect(model.tables?.[0]?.columns?.[0]).toBe('Area\nha');
  });
});
