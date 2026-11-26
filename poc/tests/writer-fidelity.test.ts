import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { addChartToXlsx } from '../scripts/lib/xlsx-chart';
import { recalcXlsx, applyEditsDetailed, writeXlsxTiered } from '../src/engine/xlsx/write';
import { parseXlsx } from '../src/engine/xlsx/parse';
import { mergeWorkbooks } from '../src/engine/xlsx/merge';
import { selfCheckXlsx } from '../src/engine/xlsx/selfcheck';
import { cellKey, type WorkbookModel } from '../src/engine/xlsx/types';

/** A workbook with a chart, a defined name, conditional formatting, data validation and a merged range. */
async function richWorkbook(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const a = wb.addWorksheet('Assumptions');
  a.getCell('A1').value = 'Assumption'; a.getCell('B1').value = 'Value';
  a.getCell('A2').value = 'Rent growth'; a.getCell('B2').value = 0.03;
  a.getCell('A3').value = 'Vacancy'; a.getCell('B3').value = 0.07;
  a.getCell('A4').value = 'Interest rate'; a.getCell('B4').value = 0.065;
  a.getCell('B3').dataValidation = { type: 'decimal', operator: 'between', allowBlank: true, formulae: [0, 0.25], showErrorMessage: true };
  const r = wb.addWorksheet('Rent Roll');
  const rows: (string | number | null)[][] = [
    ['Rent roll', null, null, null],
    ['Acme Corp', 10000, 30, null],
    ['Northwind', 8000, 28, null],
    ['Globex', 6000, 32, null],
    ['Initech', 4000, 35, null],
    ['Total', null, null, null],
    ['Net of vacancy', null, null, null],
  ];
  rows.forEach((row, i) => row.forEach((v, j) => { if (v !== null) r.getCell(i + 1, j + 1).value = v; }));
  for (let i = 2; i <= 5; i++) r.getCell(`D${i}`).value = { formula: `B${i}*C${i}` } as ExcelJS.CellFormulaValue;
  r.getCell('B6').value = { formula: 'SUM(B2:B5)' } as ExcelJS.CellFormulaValue;
  r.getCell('D6').value = { formula: 'SUM(D2:D5)' } as ExcelJS.CellFormulaValue;
  r.getCell('D7').value = { formula: 'D6*(1-Assumptions!B3)' } as ExcelJS.CellFormulaValue;
  r.mergeCells('A1:D1');
  r.getCell('A1').font = { bold: true };
  r.addConditionalFormatting({ ref: 'D2:D5', rules: [{ type: 'cellIs', operator: 'greaterThan', priority: 1, formulae: ['250000'], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFC6EFCE' } } } }] });
  r.getCell('C2').dataValidation = { type: 'decimal', operator: 'between', allowBlank: true, formulae: [0, 200] };
  wb.definedNames.add("'Rent Roll'!$D$6", 'TotalRent');
  wb.definedNames.add('Assumptions!$B$4', 'InterestRate');
  const raw = Buffer.from((await wb.xlsx.writeBuffer()) as ArrayBuffer);
  const calc = await recalcXlsx(raw);
  return addChartToXlsx(calc, {
    sheet: 'Rent Roll', title: 'Annual rent by tenant', categories: "'Rent Roll'!$A$2:$A$5",
    series: [{ name: 'Annual rent', values: "'Rent Roll'!$D$2:$D$5" }], from: { col: 5, row: 1 }, to: { col: 12, row: 16 },
  });
}

async function parts(buf: Buffer): Promise<Map<string, Buffer>> {
  const zip = await JSZip.loadAsync(buf);
  const out = new Map<string, Buffer>();
  for (const [name, f] of Object.entries(zip.files)) if (!f.dir) out.set(name, await f.async('nodebuffer'));
  return out;
}
const cell = (m: WorkbookModel, sheet: string, r: number, c: number) => m.sheets.find((s) => s.name === sheet)!.cells[cellKey(r, c)];

describe('lossless writer', () => {
  it('browser edits that only change cells patch the package and keep the chart', async () => {
    const base = await richWorkbook();
    const out = await applyEditsDetailed(base, [{ kind: 'set', sheet: 'Assumptions', addr: 'B4', input: '6.1%' }]);
    expect(out.writer).toBe('patch');
    const p0 = await parts(base), p1 = await parts(out.buffer);
    expect([...p1.keys()].filter((k) => k.includes('chart'))).toEqual(['xl/charts/chart1.xml']);
    expect(p1.get('xl/charts/chart1.xml')!.equals(p0.get('xl/charts/chart1.xml')!)).toBe(true);
  });

  it('a cell-only three-way merge leaves every untouched package part byte-identical', async () => {
    const base = await richWorkbook();
    const main = (await applyEditsDetailed(base, [{ kind: 'set', sheet: 'Assumptions', addr: 'B4', input: '6.1%' }])).buffer;
    const branch = (await applyEditsDetailed(base, [
      { kind: 'set', sheet: 'Rent Roll', addr: 'C3', input: '29.5' },
      { kind: 'set', sheet: 'Rent Roll', addr: 'D5', input: '=B5*C5*1.02' },
    ])).buffer;
    const [B, O, T] = await Promise.all([parseXlsx(base), parseXlsx(main), parseXlsx(branch)]);
    const r = mergeWorkbooks(B, O, T);
    expect(r.conflicts).toEqual([]);
    const out = await writeXlsxTiered(r.model, r.plan, { base, main, branch }, O);
    expect(out.writer).toBe('patch');
    const pm = await parts(main), px = await parts(out.buffer);
    // only the sheet whose cells changed is rewritten; Main's workbook part already asks for recalculation
    expect(out.touched).toEqual(['xl/worksheets/sheet2.xml']);
    for (const [name, bytes] of pm) {
      if (out.touched!.includes(name)) continue;
      expect(px.get(name), name).toBeDefined();
      expect(px.get(name)!.equals(bytes), `${name} byte-identical`).toBe(true);
    }
    expect([...px.keys()].sort()).toEqual([...pm.keys()].sort());
    // the rewritten sheet still has its merged range, conditional format, validation and drawing
    const sheet = px.get('xl/worksheets/sheet2.xml')!.toString();
    expect(sheet).toContain('<mergeCell ref="A1:D1"/>');
    expect(sheet).toMatch(/<conditionalFormatting sqref="D2:D5">/);
    expect(sheet).toMatch(/<dataValidation [^>]*sqref="C2"/);
    expect(sheet).toMatch(/<drawing r:id="/);
    expect(px.get('xl/workbook.xml')!.toString()).toContain('TotalRent');
    // and the merged cells are right, formulas included
    const M = await parseXlsx(out.buffer);
    expect(cell(M, 'Assumptions', 4, 2).value).toBe(0.061);
    expect(cell(M, 'Rent Roll', 3, 3).value).toBe(29.5);
    expect(cell(M, 'Rent Roll', 5, 4).formula).toBe('B5*C5*1.02');
    expect(cell(M, 'Rent Roll', 6, 4).formula).toBe('SUM(D2:D5)');
    expect(cell(M, 'Rent Roll', 6, 4).value).toBeCloseTo(300000 + 236000 + 192000 + 142800, 6);
    // and the merge proves itself
    const check = selfCheckXlsx(B, O, T, M, r.conflicts);
    expect(check.residue).toEqual([]);
    expect(check.confirmed).toEqual({ fromMain: 1, fromDraft: 2, decisions: 0 });
  });

  it('a merge that inserts a row patches the sheet and shifts merged cells, formats, validation, chart and names', async () => {
    const base = await richWorkbook();
    const main = (await applyEditsDetailed(base, [{ kind: 'set', sheet: 'Assumptions', addr: 'B2', input: '2.5%' }])).buffer;
    const ins = await applyEditsDetailed(base, [
      { kind: 'insertRow', sheet: 'Rent Roll', row: 4 },
      { kind: 'set', sheet: 'Rent Roll', addr: 'A4', input: 'Hooli' },
      { kind: 'set', sheet: 'Rent Roll', addr: 'B4', input: '2000' },
      { kind: 'set', sheet: 'Rent Roll', addr: 'C4', input: '40' },
      { kind: 'set', sheet: 'Rent Roll', addr: 'D4', input: '=B4*C4' },
    ]);
    expect(ins.writer).toBe('patch');
    const branch = ins.buffer;
    const [B, O, T] = await Promise.all([parseXlsx(base), parseXlsx(main), parseXlsx(branch)]);
    const r = mergeWorkbooks(B, O, T);
    const out = await writeXlsxTiered(r.model, r.plan, { base, main, branch }, O);
    expect(out.writer).toBe('patch');
    expect(out.restructured).toEqual(['Rent Roll']);
    const px = await parts(out.buffer), pm = await parts(main);
    const sheet = px.get('xl/worksheets/sheet2.xml')!.toString();
    expect(sheet).toContain('<mergeCell ref="A1:D1"/>');
    expect(sheet).toMatch(/<conditionalFormatting sqref="D2:D6">/);
    expect(sheet).toMatch(/<dataValidation [^>]*sqref="C2"/);
    expect(px.get('xl/charts/chart1.xml')!.toString()).toContain("<c:f>'Rent Roll'!$D$2:$D$6</c:f>");
    expect(px.get('xl/workbook.xml')!.toString()).toContain("'Rent Roll'!$D$7");
    expect(px.get('xl/styles.xml')!.equals(pm.get('xl/styles.xml')!)).toBe(true);
    expect(px.get('xl/drawings/drawing1.xml')).toBeDefined();
    const M = await parseXlsx(out.buffer);
    expect(cell(M, 'Rent Roll', 4, 1).value).toBe('Hooli');
    expect(cell(M, 'Rent Roll', 7, 4).formula).toBe('SUM(D2:D6)');
    expect(cell(M, 'Rent Roll', 8, 4).formula).toBe('D7*(1-Assumptions!B3)');
    expect(cell(M, 'Assumptions', 2, 2).value).toBe(0.025);
    expect(cell(M, 'Rent Roll', 1, 1).text).toBe('Rent roll');
    expect(selfCheckXlsx(B, O, T, M, r.conflicts).residue).toEqual([]);
  });

  it('falls back to a rebuild, with a warning, when a sheet is added', async () => {
    const base = await richWorkbook();
    const main = (await applyEditsDetailed(base, [{ kind: 'set', sheet: 'Assumptions', addr: 'B4', input: '6.1%' }])).buffer;
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(base as unknown as ExcelJS.Buffer);
    wb.addWorksheet('Notes').getCell('A1').value = 'Added in the draft';
    const branch = Buffer.from((await wb.xlsx.writeBuffer()) as ArrayBuffer);
    const [B, O, T] = await Promise.all([parseXlsx(base), parseXlsx(main), parseXlsx(branch)]);
    const r = mergeWorkbooks(B, O, T);
    const out = await writeXlsxTiered(r.model, r.plan, { base, main, branch }, O);
    expect(out.writer).toBe('rebuild');
    expect(out.notices[0]).toMatch(/rebuilt because sheets were added.*Charts, pivot tables, images, macros/);
    const M = await parseXlsx(out.buffer);
    expect(M.sheets.map((x) => x.name)).toEqual(['Assumptions', 'Rent Roll', 'Notes']);
    expect(selfCheckXlsx(B, O, T, M, r.conflicts).residue).toEqual([]);
  });

  it('the self-check catches a merged file that lost or invented a change', async () => {
    const base = await richWorkbook();
    const main = (await applyEditsDetailed(base, [{ kind: 'set', sheet: 'Assumptions', addr: 'B4', input: '6.1%' }])).buffer;
    const branch = (await applyEditsDetailed(base, [{ kind: 'set', sheet: 'Rent Roll', addr: 'C3', input: '29.5' }])).buffer;
    const [B, O, T] = await Promise.all([parseXlsx(base), parseXlsx(main), parseXlsx(branch)]);
    const r = mergeWorkbooks(B, O, T);
    const good = await parseXlsx((await writeXlsxTiered(r.model, r.plan, { base, main, branch }, O)).buffer);
    // simulate a writer that dropped the draft's change and invented another
    const bad: WorkbookModel = JSON.parse(JSON.stringify(good));
    const rr = bad.sheets.find((s) => s.name === 'Rent Roll')!;
    rr.cells[cellKey(3, 3)].value = 28;
    rr.cells[cellKey(2, 2)].value = 11000;
    const check = selfCheckXlsx(B, O, T, bad, r.conflicts);
    expect(check.ok).toBe(false);
    expect(check.residue.some((x) => x.includes('Rent Roll!C3') && x.includes('did not arrive'))).toBe(true);
    expect(check.residue.some((x) => x.includes('Unexplained difference') && x.includes('Rent Roll!B2'))).toBe(true);
  });
});
