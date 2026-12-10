/**
 * Worksheet part names (the fifth review: whether rebuilt worksheets getting
 * new part names breaks links into the package). ExcelJS reads a sheet only
 * from `xl/worksheets/sheetN.xml`: a workbook keeping one elsewhere lost that
 * sheet without a word, and a merge then rebuilt the file without it. It is
 * refused now. Parts numbered in another order than the sheets are read
 * through the workbook's relationships, and a rebuild of them validates clean.
 */
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { validatePackage } from '../../src/engine/common/validate';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEdit } from './builders/edits';

const CHARTS = readFileSync('tests/fixtures/real/xlsx/WithThreeCharts.xlsx');

const relsOf = (part: string) => part.replace(/([^/]+)$/, '_rels/$1.rels');

/** The workbook with its sheet parts moved: `from` part name to `to`, rels and content types too. */
async function moved(names: Record<string, string>): Promise<Buffer> {
  const source = await JSZip.loadAsync(CHARTS);
  const zip = new JSZip();
  for (const file of Object.values(source.files)) {
    if (file.dir) continue;
    let name = file.name;
    let body = await file.async('string');
    for (const [from, to] of Object.entries(names)) {
      if (file.name === from) name = to;
      if (file.name === relsOf(from)) {
        name = relsOf(to);
        const depth = to.split('/').length - from.split('/').length;
        body = body.replace(/Target="\.\.\//g, `Target="${'../'.repeat(depth + 1)}`);
      }
    }
    if (name === 'xl/_rels/workbook.xml.rels' || name === '[Content_Types].xml') {
      const marks = Object.keys(names).map((from, i) => [from.replace(/^xl\//, ''), `@${i}@`]);
      for (const [from, mark] of marks) body = body.split(from).join(mark);
      Object.values(names).forEach((to, i) => {
        body = body.split(`@${i}@`).join(to.replace(/^xl\//, ''));
      });
    }
    zip.file(name, body);
  }
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('worksheet part names', () => {
  it('refuses a workbook keeping a sheet under a name ExcelJS does not read, naming it', async () => {
    const file = await moved({ 'xl/worksheets/sheet2.xml': 'xl/worksheets/data/Sales.xml' });
    expect(validatePackage(file, { cells: true })).toEqual([]);
    await expect(parseXlsx(file)).rejects.toThrow(/xl\/worksheets\/data\/Sales\.xml/);
  });

  it('reads parts numbered in another order through the relationships, and rebuilds them clean', async () => {
    const file = await moved({
      'xl/worksheets/sheet1.xml': 'xl/worksheets/sheet3.xml',
      'xl/worksheets/sheet3.xml': 'xl/worksheets/sheet1.xml',
    });
    const model = await parseXlsx(file);
    const plain = await parseXlsx(CHARTS);
    expect(model.sheets.map((sheet) => [sheet.name, Object.keys(sheet.cells).length])).toEqual(
      plain.sheets.map((sheet) => [sheet.name, Object.keys(sheet.cells).length]),
    );
    const edit = applyEdit(model, { kind: 'insert', axis: 'col', sheet: 0, at: 1 });
    const out = await xlsxEngine
      .merge(model, model, edit, {})
      .write({ base: file, main: file, branch: file });
    expect(out.writer).toBe('rebuild');
    expect(validatePackage(out.buffer, { cells: true })).toEqual([]);
    expect((await parseXlsx(out.buffer)).sheets.map((sheet) => sheet.name)).toEqual([
      'Sheet1',
      'Sheet2',
      'Sheet3',
    ]);
  });
});
