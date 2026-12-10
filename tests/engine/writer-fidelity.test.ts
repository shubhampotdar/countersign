import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { addChartToXlsx } from '../../scripts/lib/xlsx-chart';
import { buildModel } from '../../scripts/seed-files';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { selfCheckXlsx } from '../../src/engine/xlsx/selfcheck';
import { cellKey, type CellModel, type WorkbookModel } from '../../src/engine/xlsx/types';
import { applyEditsDetailed, recalcXlsx, writeXlsxTiered } from '../../src/engine/xlsx/write';
import { must, sheetNamed, sorted } from '../helpers';

/** A workbook with a chart, a defined name, conditional formatting, data validation and a merged range. */
async function richWorkbook(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const a = wb.addWorksheet('Assumptions');
  a.getCell('A1').value = 'Assumption';
  a.getCell('B1').value = 'Value';
  a.getCell('A2').value = 'Rent growth';
  a.getCell('B2').value = 0.03;
  a.getCell('A3').value = 'Vacancy';
  a.getCell('B3').value = 0.07;
  a.getCell('A4').value = 'Interest rate';
  a.getCell('B4').value = 0.065;
  a.getCell('B3').dataValidation = {
    type: 'decimal',
    operator: 'between',
    allowBlank: true,
    formulae: [0, 0.25],
    showErrorMessage: true,
  };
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
  rows.forEach((row, i) =>
    row.forEach((v, j) => {
      if (v !== null) r.getCell(i + 1, j + 1).value = v;
    }),
  );
  for (let i = 2; i <= 5; i++)
    r.getCell(`D${i}`).value = { formula: `B${i}*C${i}` } as ExcelJS.CellFormulaValue;
  r.getCell('B6').value = { formula: 'SUM(B2:B5)' } as ExcelJS.CellFormulaValue;
  r.getCell('D6').value = { formula: 'SUM(D2:D5)' } as ExcelJS.CellFormulaValue;
  r.getCell('D7').value = { formula: 'D6*(1-Assumptions!B3)' } as ExcelJS.CellFormulaValue;
  r.mergeCells('A1:D1');
  r.getCell('A1').font = { bold: true };
  r.addConditionalFormatting({
    ref: 'D2:D5',
    rules: [
      {
        type: 'cellIs',
        operator: 'greaterThan',
        priority: 1,
        formulae: ['250000'],
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFC6EFCE' } } },
      },
    ],
  });
  r.getCell('C2').dataValidation = {
    type: 'decimal',
    operator: 'between',
    allowBlank: true,
    formulae: [0, 200],
  };
  wb.definedNames.add("'Rent Roll'!$D$6", 'TotalRent');
  wb.definedNames.add('Assumptions!$B$4', 'InterestRate');
  const raw = Buffer.from((await wb.xlsx.writeBuffer()) as ArrayBuffer);
  const calc = await recalcXlsx(raw);
  return addChartToXlsx(calc, {
    sheet: 'Rent Roll',
    title: 'Annual rent by tenant',
    categories: "'Rent Roll'!$A$2:$A$5",
    series: [{ name: 'Annual rent', values: "'Rent Roll'!$D$2:$D$5" }],
    from: { col: 5, row: 1 },
    to: { col: 12, row: 16 },
  });
}

async function parts(buf: Buffer): Promise<Map<string, Buffer>> {
  const zip = await JSZip.loadAsync(buf);
  const out = new Map<string, Buffer>();
  for (const [name, f] of Object.entries(zip.files))
    if (!f.dir) out.set(name, await f.async('nodebuffer'));
  return out;
}
/** A package part by path, failing the test when the package does not have it. */
const part = (packageParts: Map<string, Buffer>, name: string): Buffer =>
  must(packageParts.get(name), `package part ${name}`);
const cell = (m: WorkbookModel, sheet: string, r: number, c: number): CellModel =>
  sheetNamed(m, sheet).cells[cellKey(r, c)];

describe('lossless writer', () => {
  it('patches the package for browser edits that only change cells, keeping the chart', async () => {
    const base = await richWorkbook();
    const out = await applyEditsDetailed(base, [
      { kind: 'set', sheet: 'Assumptions', addr: 'B4', input: '6.1%' },
    ]);
    expect(out.writer).toBe('patch');
    const before = await parts(base);
    const after = await parts(out.buffer);
    expect([...after.keys()].filter((k) => k.includes('chart'))).toEqual(['xl/charts/chart1.xml']);
    const chart = 'xl/charts/chart1.xml';
    expect(part(after, chart).equals(part(before, chart))).toBe(true);
  });

  it('leaves every untouched package part byte-identical in a cell-only three-way merge', async () => {
    const base = await richWorkbook();
    const main = (
      await applyEditsDetailed(base, [
        { kind: 'set', sheet: 'Assumptions', addr: 'B4', input: '6.1%' },
      ])
    ).buffer;
    const branch = (
      await applyEditsDetailed(base, [
        { kind: 'set', sheet: 'Rent Roll', addr: 'C3', input: '29.5' },
        { kind: 'set', sheet: 'Rent Roll', addr: 'D5', input: '=B5*C5*1.02' },
      ])
    ).buffer;
    const [baseModel, mainModel, branchModel] = await Promise.all([
      parseXlsx(base),
      parseXlsx(main),
      parseXlsx(branch),
    ]);
    const r = mergeWorkbooks(baseModel, mainModel, branchModel);
    expect(r.conflicts).toEqual([]);
    const out = await writeXlsxTiered(
      r.model,
      r.plan,
      { base, main, branch },
      DEFAULT_LIMITS,
      mainModel,
    );
    expect(out.writer).toBe('patch');
    const mainParts = await parts(main);
    const mergedParts = await parts(out.buffer);
    // only the sheet whose cells changed is rewritten; Main's workbook part already asks for recalculation
    const touched = must(out.touched, 'the parts the patch writer rewrote');
    expect(touched).toEqual(['xl/worksheets/sheet2.xml']);
    for (const [name, bytes] of mainParts) {
      if (touched.includes(name)) continue;
      expect(part(mergedParts, name).equals(bytes), `${name} byte-identical`).toBe(true);
    }
    expect(sorted(mergedParts.keys())).toEqual(sorted(mainParts.keys()));
    // the rewritten sheet still has its merged range, conditional format, validation and drawing
    const sheet = part(mergedParts, 'xl/worksheets/sheet2.xml').toString();
    expect(sheet).toContain('<mergeCell ref="A1:D1"/>');
    expect(sheet).toMatch(/<conditionalFormatting sqref="D2:D5">/);
    expect(sheet).toMatch(/<dataValidation [^>]*sqref="C2"/);
    expect(sheet).toMatch(/<drawing r:id="/);
    expect(part(mergedParts, 'xl/workbook.xml').toString()).toContain('TotalRent');
    // and the merged cells are right, formulas included
    const merged = await parseXlsx(out.buffer);
    expect(cell(merged, 'Assumptions', 4, 2).value).toBe(0.061);
    expect(cell(merged, 'Rent Roll', 3, 3).value).toBe(29.5);
    expect(cell(merged, 'Rent Roll', 5, 4).formula).toBe('B5*C5*1.02');
    expect(cell(merged, 'Rent Roll', 6, 4).formula).toBe('SUM(D2:D5)');
    expect(cell(merged, 'Rent Roll', 6, 4).value).toBeCloseTo(300000 + 236000 + 192000 + 142800, 6);
    // and the merge proves itself
    const check = selfCheckXlsx(baseModel, mainModel, branchModel, merged, r.conflicts);
    expect(check.residue).toEqual([]);
    expect(check.confirmed).toEqual({ fromMain: 1, fromDraft: 2, decisions: 0 });
  });

  it('patches the sheet for a merge that inserts a row, shifting merged cells, formats, validation, chart and names', async () => {
    const base = await richWorkbook();
    const main = (
      await applyEditsDetailed(base, [
        { kind: 'set', sheet: 'Assumptions', addr: 'B2', input: '2.5%' },
      ])
    ).buffer;
    const ins = await applyEditsDetailed(base, [
      { kind: 'insertRow', sheet: 'Rent Roll', row: 4 },
      { kind: 'set', sheet: 'Rent Roll', addr: 'A4', input: 'Hooli' },
      { kind: 'set', sheet: 'Rent Roll', addr: 'B4', input: '2000' },
      { kind: 'set', sheet: 'Rent Roll', addr: 'C4', input: '40' },
      { kind: 'set', sheet: 'Rent Roll', addr: 'D4', input: '=B4*C4' },
    ]);
    expect(ins.writer).toBe('patch');
    const branch = ins.buffer;
    const [baseModel, mainModel, branchModel] = await Promise.all([
      parseXlsx(base),
      parseXlsx(main),
      parseXlsx(branch),
    ]);
    const r = mergeWorkbooks(baseModel, mainModel, branchModel);
    const out = await writeXlsxTiered(
      r.model,
      r.plan,
      { base, main, branch },
      DEFAULT_LIMITS,
      mainModel,
    );
    expect(out.writer).toBe('patch');
    expect(out.restructured).toEqual(['Rent Roll']);
    const mergedParts = await parts(out.buffer);
    const mainParts = await parts(main);
    const sheet = part(mergedParts, 'xl/worksheets/sheet2.xml').toString();
    expect(sheet).toContain('<mergeCell ref="A1:D1"/>');
    expect(sheet).toMatch(/<conditionalFormatting sqref="D2:D6">/);
    expect(sheet).toMatch(/<dataValidation [^>]*sqref="C2"/);
    expect(part(mergedParts, 'xl/charts/chart1.xml').toString()).toContain(
      "<c:f>'Rent Roll'!$D$2:$D$6</c:f>",
    );
    expect(part(mergedParts, 'xl/workbook.xml').toString()).toContain("'Rent Roll'!$D$7");
    const styles = 'xl/styles.xml';
    expect(part(mergedParts, styles).equals(part(mainParts, styles))).toBe(true);
    expect(mergedParts.get('xl/drawings/drawing1.xml')).toBeDefined();
    const merged = await parseXlsx(out.buffer);
    expect(cell(merged, 'Rent Roll', 4, 1).value).toBe('Hooli');
    expect(cell(merged, 'Rent Roll', 7, 4).formula).toBe('SUM(D2:D6)');
    expect(cell(merged, 'Rent Roll', 8, 4).formula).toBe('D7*(1-Assumptions!B3)');
    expect(cell(merged, 'Assumptions', 2, 2).value).toBe(0.025);
    expect(cell(merged, 'Rent Roll', 1, 1).text).toBe('Rent roll');
    expect(selfCheckXlsx(baseModel, mainModel, branchModel, merged, r.conflicts).residue).toEqual(
      [],
    );
  });

  it('falls back to a rebuild, with a warning, when a sheet is added', async () => {
    const base = await richWorkbook();
    const main = (
      await applyEditsDetailed(base, [
        { kind: 'set', sheet: 'Assumptions', addr: 'B4', input: '6.1%' },
      ])
    ).buffer;
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(base as unknown as ExcelJS.Buffer);
    wb.addWorksheet('Notes').getCell('A1').value = 'Added in the draft';
    const branch = Buffer.from((await wb.xlsx.writeBuffer()) as ArrayBuffer);
    const [baseModel, mainModel, branchModel] = await Promise.all([
      parseXlsx(base),
      parseXlsx(main),
      parseXlsx(branch),
    ]);
    const r = mergeWorkbooks(baseModel, mainModel, branchModel);
    const out = await writeXlsxTiered(
      r.model,
      r.plan,
      { base, main, branch },
      DEFAULT_LIMITS,
      mainModel,
    );
    expect(out.writer).toBe('rebuild');
    expect(out.notices[0]).toMatch(
      // what a rebuild drops is named (nothing-lost.test.ts): this workbook's chart
      /^The file was rebuilt because sheets were added or removed\. It does not have 1 chart and 1 drawing that Main’s file has/,
    );
    const merged = await parseXlsx(out.buffer);
    expect(merged.sheets.map((x) => x.name)).toEqual(['Assumptions', 'Rent Roll', 'Notes']);
    expect(selfCheckXlsx(baseModel, mainModel, branchModel, merged, r.conflicts).residue).toEqual(
      [],
    );
  });

  it('self-check rejects a merged file that lost or invented a change', async () => {
    const base = await richWorkbook();
    const main = (
      await applyEditsDetailed(base, [
        { kind: 'set', sheet: 'Assumptions', addr: 'B4', input: '6.1%' },
      ])
    ).buffer;
    const branch = (
      await applyEditsDetailed(base, [
        { kind: 'set', sheet: 'Rent Roll', addr: 'C3', input: '29.5' },
      ])
    ).buffer;
    const [baseModel, mainModel, branchModel] = await Promise.all([
      parseXlsx(base),
      parseXlsx(main),
      parseXlsx(branch),
    ]);
    const r = mergeWorkbooks(baseModel, mainModel, branchModel);
    const good = await parseXlsx(
      (await writeXlsxTiered(r.model, r.plan, { base, main, branch }, DEFAULT_LIMITS, mainModel))
        .buffer,
    );
    // simulate a writer that dropped the draft's change and invented another
    const bad: WorkbookModel = JSON.parse(JSON.stringify(good));
    const rr = sheetNamed(bad, 'Rent Roll');
    rr.cells[cellKey(3, 3)].value = 28;
    rr.cells[cellKey(2, 2)].value = 11000;
    const check = selfCheckXlsx(baseModel, mainModel, branchModel, bad, r.conflicts);
    expect(check.ok).toBe(false);
    // the merge's own diffs, handed to the check so it does not build them again, change nothing
    for (const merged of [good, bad])
      expect(
        selfCheckXlsx(baseModel, mainModel, branchModel, merged, r.conflicts, {
          baseToMain: r.diffMain,
          baseToDraft: r.diffBranch,
        }),
      ).toEqual(selfCheckXlsx(baseModel, mainModel, branchModel, merged, r.conflicts));
    expect(
      check.residue.some((x) => x.includes('Rent Roll!C3') && x.includes('did not arrive')),
    ).toBe(true);
    expect(
      check.residue.some((x) => x.includes('Unexplained difference') && x.includes('Rent Roll!B2')),
    ).toBe(true);
  });
});

describe('rows inserted through the editor', () => {
  it('take the formatting of the row above, so typed dates and money display as such', async () => {
    const out = await applyEditsDetailed(await buildModel(), [
      { kind: 'insertRow', sheet: 'Rent Roll', row: 10 },
      { kind: 'set', sheet: 'Rent Roll', addr: 'A10', input: 'Brightline Dental Group' },
      { kind: 'set', sheet: 'Rent Roll', addr: 'D10', input: '2027-01-01' },
      { kind: 'set', sheet: 'Rent Roll', addr: 'F10', input: '52' },
    ]);
    expect(out.writer).toBe('patch');
    const rr = sheetNamed(await parseXlsx(out.buffer), 'Rent Roll');
    expect(rr.cells['10:4'].text).toBe('Jan 1, 2027');
    expect(rr.cells['10:6'].text).toBe('$52.00');
    expect(rr.cells['10:1'].styleKey).toBe(rr.cells['9:1'].styleKey);
  });
});
