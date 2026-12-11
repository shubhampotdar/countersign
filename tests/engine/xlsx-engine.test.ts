import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { diffWorkbooks, type SheetDiff, type WorkbookDiff } from '../../src/engine/xlsx/diff';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { writeMergedXlsx } from '../../src/engine/xlsx/rebuild';
import { cellKey, type CellModel, type WorkbookModel } from '../../src/engine/xlsx/types';
import { applyEdits } from '../../src/engine/xlsx/write';
import { makeXlsx, model, must, sheetNamed, sorted, type Spec } from '../helpers';

// A small rent roll + assumptions model with cross-sheet formulas.
const BASE: Spec = {
  Assumptions: [
    ['Assumption', 'Value'],
    ['Rent growth', 0.03],
    ['Vacancy', 0.07],
    ['Interest rate', 0.065],
  ],
  'Rent Roll': [
    ['Tenant', 'SF', 'Rent/SF', 'Annual rent'],
    ['Acme Corp', 10000, 30, '=B2*C2'],
    ['Northwind', 8000, 28, '=B3*C3'],
    ['Globex', 6000, 32, '=B4*C4'],
    ['Initech', 4000, 35, '=B5*C5'],
    ['Total', '=SUM(B2:B5)', null, '=SUM(D2:D5)'],
    ['Net of vacancy', null, null, '=D6*(1-Assumptions!B3)'],
  ],
};

const clone = (s: Spec): Spec => JSON.parse(JSON.stringify(s));

/** A cell by sheet and a one-letter address such as "D7". */
function cellOf(workbook: WorkbookModel, sheet: string, addr: string): CellModel {
  const col = addr.charCodeAt(0) - 64;
  const row = parseInt(addr.slice(1), 10);
  return sheetNamed(workbook, sheet).cells[cellKey(row, col)];
}

function sheetDiffNamed(diff: WorkbookDiff, name: string): SheetDiff {
  return must(
    diff.sheets.find((sheet) => sheet.newName === name),
    `a diff of sheet "${name}"`,
  );
}

describe('spreadsheet diff', () => {
  it('reports an inserted row and the recalculated totals, not the references it shifted', async () => {
    const after = clone(BASE);
    // insert "Hooli" after Northwind (new row 4); everything below shifts down by one
    after['Rent Roll'] = [
      ['Tenant', 'SF', 'Rent/SF', 'Annual rent'],
      ['Acme Corp', 10000, 30, '=B2*C2'],
      ['Northwind', 8000, 28, '=B3*C3'],
      ['Hooli', 2000, 40, '=B4*C4'],
      ['Globex', 6000, 32, '=B5*C5'],
      ['Initech', 4000, 35, '=B6*C6'],
      ['Total', '=SUM(B2:B6)', null, '=SUM(D2:D6)'],
      ['Net of vacancy', null, null, '=D7*(1-Assumptions!B3)'],
    ];
    const d = diffWorkbooks(await model(BASE), await model(after));
    const rr = sheetDiffNamed(d, 'Rent Roll');
    expect(rr.counts.rowsInserted).toBe(1);
    expect(rr.structural[0]).toMatchObject({ kind: 'row-inserted', index: 4, label: 'Hooli' });
    expect(rr.counts.formula).toBe(0);
    expect(rr.counts.input).toBe(0);
    // SF total, rent total and net-of-vacancy are recalculated only
    expect(sorted(rr.changes.map((c) => `${c.type}:${c.newAddr}`))).toEqual([
      'recalc:B7',
      'recalc:D7',
      'recalc:D8',
    ]);
    expect(d.summary).toBe('3 cells changed on 1 sheet: 3 recalculated; 1 row inserted');
  });

  it('classifies an input change and its downstream recalculation separately', async () => {
    const after = clone(BASE);
    after['Rent Roll'][2][2] = 29; // Northwind rent/SF
    const d = diffWorkbooks(await model(BASE), await model(after));
    const rr = sheetDiffNamed(d, 'Rent Roll');
    const byType = (t: string) => rr.changes.filter((c) => c.type === t).map((c) => c.newAddr);
    expect(byType('input')).toEqual(['C3']);
    expect(byType('formula')).toEqual([]);
    expect(sorted(byType('recalc'))).toEqual(['D3', 'D6', 'D7']);
    expect(
      must(
        rr.changes.find((c) => c.newAddr === 'C3'),
        'a change at C3',
      ).label,
    ).toBe('Northwind · Rent/SF');
  });

  it('reports a changed formula, and flags a formula overwritten with a typed number', async () => {
    const after = clone(BASE);
    after['Rent Roll'][1][3] = '=B2*C2*1.1';
    after['Rent Roll'][3][3] = 192000; // was =B4*C4
    const d = diffWorkbooks(await model(BASE), await model(after));
    const rr = sheetDiffNamed(d, 'Rent Roll');
    const f = rr.changes.filter((c) => c.type === 'formula');
    expect(f.map((c) => c.newAddr)).toEqual(['D2', 'D4']);
    expect(f[1].hardcoded).toBe(true);
    expect(f[0].before?.formula).toBe('B2*C2');
    expect(f[0].after?.formula).toBe('B2*C2*1.1');
  });

  it('reports an inserted column and a renamed sheet, not the formulas they shifted', async () => {
    const after = clone(BASE);
    // a "Suite" column inserted at C; formulas shifted the way Excel would shift them
    after['Rent Roll'] = [
      ['Tenant', 'SF', 'Suite', 'Rent/SF', 'Annual rent'],
      ['Acme Corp', 10000, '100', 30, '=B2*D2'],
      ['Northwind', 8000, '200', 28, '=B3*D3'],
      ['Globex', 6000, '300', 32, '=B4*D4'],
      ['Initech', 4000, '400', 35, '=B5*D5'],
      ['Total', '=SUM(B2:B5)', null, null, '=SUM(E2:E5)'],
      ['Net of vacancy', null, null, null, '=E6*(1-Inputs!B3)'],
    ];
    after.Inputs = after.Assumptions;
    delete after.Assumptions;
    const d = diffWorkbooks(await model(BASE), await model(after));
    const rr = sheetDiffNamed(d, 'Rent Roll');
    expect(rr.counts.colsInserted).toBe(1);
    expect(rr.counts.formula).toBe(0);
    expect(rr.counts.input).toBe(0);
    expect(d.counts.sheetsRenamed).toBe(1);
    expect(d.sheets.find((s) => s.status === 'renamed')).toMatchObject({
      oldName: 'Assumptions',
      newName: 'Inputs',
    });
  });
});

describe('spreadsheet three-way merge', () => {
  it('merges changes to different cells and a row insertion without conflicts', async () => {
    const main = clone(BASE);
    main.Assumptions[3][1] = 0.061; // interest rate
    const branch = clone(BASE);
    branch['Rent Roll'] = [
      ['Tenant', 'SF', 'Rent/SF', 'Annual rent'],
      ['Acme Corp', 10000, 30, '=B2*C2'],
      ['Northwind', 8000, 28, '=B3*C3'],
      ['Hooli', 2000, 40, '=B4*C4'],
      ['Globex', 6000, 32, '=B5*C5'],
      ['Initech', 4000, 35, '=B6*C6'],
      ['Total', '=SUM(B2:B6)', null, '=SUM(D2:D6)'],
      ['Net of vacancy', null, null, '=D7*(1-Assumptions!B3)'],
    ];
    branch.Assumptions[2][1] = 0.05; // vacancy
    const r = mergeWorkbooks(await model(BASE), await model(main), await model(branch));
    expect(r.conflicts).toEqual([]);
    const m = r.model;
    expect(cellOf(m, 'Assumptions', 'B4').value).toBe(0.061);
    expect(cellOf(m, 'Assumptions', 'B3').value).toBe(0.05);
    expect(cellOf(m, 'Rent Roll', 'A4').value).toBe('Hooli');
    expect(cellOf(m, 'Rent Roll', 'D7').formula).toBe('SUM(D2:D6)');
    expect(cellOf(m, 'Rent Roll', 'D8').formula).toBe('D7*(1-Assumptions!B3)');
    // recalculated: 300000+224000+80000+192000+140000 = 936000; *(1-0.05)
    expect(cellOf(m, 'Rent Roll', 'D7').value).toBe(936000);
    expect(cellOf(m, 'Rent Roll', 'D8').value).toBeCloseTo(889200, 6);
  });

  it('interleaves rows inserted on both sides and keeps every formula consistent', async () => {
    const main = clone(BASE);
    main['Rent Roll'] = [
      ['Tenant', 'SF', 'Rent/SF', 'Annual rent'],
      ['Acme Corp', 10000, 30, '=B2*C2'],
      ['Umbrella', 1000, 50, '=B3*C3'],
      ['Northwind', 8000, 28, '=B4*C4'],
      ['Globex', 6000, 32, '=B5*C5'],
      ['Initech', 4000, 35, '=B6*C6'],
      ['Total', '=SUM(B2:B6)', null, '=SUM(D2:D6)'],
      ['Net of vacancy', null, null, '=D7*(1-Assumptions!B3)'],
    ];
    const branch = clone(BASE);
    branch['Rent Roll'] = [
      ['Tenant', 'SF', 'Rent/SF', 'Annual rent'],
      ['Acme Corp', 10000, 30, '=B2*C2'],
      ['Northwind', 8000, 28, '=B3*C3'],
      ['Globex', 6000, 32, '=B4*C4'],
      ['Hooli', 2000, 40, '=B5*C5'],
      ['Initech', 4000, 35, '=B6*C6'],
      ['Total', '=SUM(B2:B6)', null, '=SUM(D2:D6)'],
      ['Net of vacancy', null, null, '=D7*(1-Assumptions!B3)'],
    ];
    const r = mergeWorkbooks(await model(BASE), await model(main), await model(branch));
    expect(r.conflicts).toEqual([]);
    const rr = sheetNamed(r.model, 'Rent Roll');
    const names = [2, 3, 4, 5, 6, 7].map((row) => rr.cells[cellKey(row, 1)].value);
    expect(names).toEqual(['Acme Corp', 'Umbrella', 'Northwind', 'Globex', 'Hooli', 'Initech']);
    expect(rr.cells[cellKey(6, 4)].formula).toBe('B6*C6'); // Hooli's own row
    expect(rr.cells[cellKey(8, 4)].formula).toBe('SUM(D2:D7)');
    expect(rr.cells[cellKey(9, 4)].formula).toBe('D8*(1-Assumptions!B3)');
  });

  it('reports a same-cell conflict and applies the chosen resolution', async () => {
    const main = clone(BASE);
    main.Assumptions[3][1] = 0.061;
    const branch = clone(BASE);
    branch.Assumptions[3][1] = 0.0625;
    const baseModel = await model(BASE);
    const mainModel = await model(main);
    const branchModel = await model(branch);
    const r = mergeWorkbooks(baseModel, mainModel, branchModel);
    expect(r.conflicts).toHaveLength(1);
    const c = r.conflicts[0];
    expect(c).toMatchObject({
      kind: 'cell',
      sheet: 'Assumptions',
      location: 'B4',
      label: 'Interest rate · Value',
    });
    expect(c.base?.text).toBe('0.065');
    expect(c.main?.text).toBe('0.061');
    expect(c.branch?.text).toBe('0.0625');
    expect(r.unresolved).toHaveLength(1);
    const r2 = mergeWorkbooks(baseModel, mainModel, branchModel, { [c.id]: 'branch' });
    expect(r2.unresolved).toHaveLength(0);
    expect(cellOf(r2.model, 'Assumptions', 'B4').value).toBe(0.0625);
    const r3 = mergeWorkbooks(baseModel, mainModel, branchModel, { [c.id]: 'custom:6.2%' });
    expect(cellOf(r3.model, 'Assumptions', 'B4').value).toBeCloseTo(0.062, 10);
  });

  it('reports delete-versus-edit when one side deletes a row the other edited', async () => {
    const main = clone(BASE);
    main['Rent Roll'] = [
      ['Tenant', 'SF', 'Rent/SF', 'Annual rent'],
      ['Acme Corp', 10000, 30, '=B2*C2'],
      ['Globex', 6000, 32, '=B3*C3'],
      ['Initech', 4000, 35, '=B4*C4'],
      ['Total', '=SUM(B2:B4)', null, '=SUM(D2:D4)'],
      ['Net of vacancy', null, null, '=D5*(1-Assumptions!B3)'],
    ];
    const branch = clone(BASE);
    branch['Rent Roll'][2][2] = 29.5; // Northwind rent
    const baseModel = await model(BASE);
    const mainModel = await model(main);
    const branchModel = await model(branch);
    const r = mergeWorkbooks(baseModel, mainModel, branchModel);
    expect(r.conflicts).toHaveLength(1);
    expect(r.conflicts[0]).toMatchObject({
      kind: 'row-delete-edit',
      sheet: 'Rent Roll',
      label: 'Northwind',
    });
    // accept the deletion
    const del = mergeWorkbooks(baseModel, mainModel, branchModel, {
      [r.conflicts[0].id]: 'delete',
    });
    const rrDel = sheetNamed(del.model, 'Rent Roll');
    expect(rrDel.cells[cellKey(3, 1)].value).toBe('Globex');
    expect(rrDel.cells[cellKey(5, 4)].formula).toBe('SUM(D2:D4)');
    // keep the row with the draft's edit
    const keep = mergeWorkbooks(baseModel, mainModel, branchModel, { [r.conflicts[0].id]: 'keep' });
    const rrKeep = sheetNamed(keep.model, 'Rent Roll');
    expect(rrKeep.cells[cellKey(3, 1)].value).toBe('Northwind');
    expect(rrKeep.cells[cellKey(3, 3)].value).toBe(29.5);
    expect(rrKeep.cells[cellKey(6, 4)].formula).toBe('SUM(D2:D5)');
  });

  it('reports delete-versus-edit for a sheet deleted on one side and edited on the other', async () => {
    const main = clone(BASE);
    main.Notes = [['Note'], ['Main added this sheet']];
    const branch = clone(BASE);
    branch.Assumptions[1][1] = 0.025;
    const mainNoAssumptions = clone(main);
    delete mainNoAssumptions.Assumptions;
    mainNoAssumptions['Rent Roll'][6][3] = '=D6';
    const r = mergeWorkbooks(
      await model(BASE),
      await model(mainNoAssumptions),
      await model(branch),
    );
    expect(r.conflicts.map((c) => c.kind)).toEqual(['sheet-delete-edit']);
  });

  it('reports a dangling reference when a new formula points at a row the other side deleted', async () => {
    const main = clone(BASE);
    main['Rent Roll'] = [
      ['Tenant', 'SF', 'Rent/SF', 'Annual rent'],
      ['Acme Corp', 10000, 30, '=B2*C2'],
      ['Globex', 6000, 32, '=B3*C3'],
      ['Initech', 4000, 35, '=B4*C4'],
      ['Total', '=SUM(B2:B4)', null, '=SUM(D2:D4)'],
      ['Net of vacancy', null, null, '=D5*(1-Assumptions!B3)'],
    ];
    const branch = clone(BASE);
    branch.Assumptions.push(['Northwind rent check', "='Rent Roll'!C3*2"]);
    const r = mergeWorkbooks(await model(BASE), await model(main), await model(branch));
    expect(r.conflicts).toHaveLength(1);
    expect(r.conflicts[0].id.startsWith('ref|branch|Assumptions|5|2')).toBe(true);
    expect(cellOf(r.model, 'Assumptions', 'B5').formula).toBe('#REF!*2');
  });

  it('writes a merged .xlsx that re-opens with formulas intact and styles preserved', async () => {
    const main = clone(BASE);
    main.Assumptions[3][1] = 0.061;
    const branch = clone(BASE);
    branch['Rent Roll'] = [
      ['Tenant', 'SF', 'Rent/SF', 'Annual rent'],
      ['Acme Corp', 10000, 30, '=B2*C2'],
      ['Northwind', 8000, 28, '=B3*C3'],
      ['Hooli', 2000, 40, '=B4*C4'],
      ['Globex', 6000, 32, '=B5*C5'],
      ['Initech', 4000, 35, '=B6*C6'],
      ['Total', '=SUM(B2:B6)', null, '=SUM(D2:D6)'],
      ['Net of vacancy', null, null, '=D7*(1-Assumptions!B3)'],
    ];
    const bufs = {
      base: await makeXlsx(BASE),
      main: await makeXlsx(main),
      branch: await makeXlsx(branch),
    };
    const r = mergeWorkbooks(
      await parseXlsx(bufs.base),
      await parseXlsx(bufs.main),
      await parseXlsx(bufs.branch),
    );
    const out = await writeMergedXlsx(r.model, r.plan, bufs, DEFAULT_LIMITS);
    // re-open with ExcelJS directly (independent of our parser)
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(out as unknown as ExcelJS.Buffer);
    expect(wb.worksheets.map((w) => w.name)).toEqual(['Assumptions', 'Rent Roll']);
    const rr = must(wb.getWorksheet('Rent Roll'), 'the Rent Roll worksheet');
    expect(rr.getCell('A4').value).toBe('Hooli');
    expect(rr.getCell('D7').formula).toBe('SUM(D2:D6)');
    expect(rr.getCell('D7').result).toBe(936000);
    expect(rr.getCell('D8').formula).toBe('D7*(1-Assumptions!B3)');
    expect(rr.getCell('A1').font?.bold).toBe(true); // header style survived the rebuild
    expect(
      must(wb.getWorksheet('Assumptions'), 'the Assumptions worksheet').getCell('B4').value,
    ).toBe(0.061);
    // and our own parser agrees
    const again = await parseXlsx(out);
    expect(diffWorkbooks(r.model, again).summary).toBe('No changes');
  });

  it('applies in-browser cell edits and a row insertion, then recalculates', async () => {
    const buf = await makeXlsx(BASE);
    const edited = await applyEdits(buf, [
      { kind: 'insertRow', sheet: 'Rent Roll', row: 4 },
      { kind: 'set', sheet: 'Rent Roll', addr: 'A4', input: 'Hooli' },
      { kind: 'set', sheet: 'Rent Roll', addr: 'B4', input: '2,000' },
      { kind: 'set', sheet: 'Rent Roll', addr: 'C4', input: '40' },
      { kind: 'set', sheet: 'Rent Roll', addr: 'D4', input: '=B4*C4' },
    ]);
    const m = await parseXlsx(edited);
    expect(cellOf(m, 'Rent Roll', 'D7').formula).toBe('SUM(D2:D6)');
    expect(cellOf(m, 'Rent Roll', 'D7').value).toBe(936000);
    const d = diffWorkbooks(await parseXlsx(buf), m);
    expect(d.counts.rowsInserted).toBe(1);
    expect(d.counts.formula).toBe(0);
  });
});

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONTH_COLS = 'BCDEFGHIJKLM'.split('');

/** A twelve-month forecast: revenue, then a growth row whose formulas are written per month. */
function forecast(growthLabel: string, growthFormula: (col: string) => string): Spec {
  return {
    Forecast: [
      ['Line', ...MONTHS],
      ['Revenue', ...MONTHS.map((_, i) => 100 + i)],
      [growthLabel, ...MONTH_COLS.map(growthFormula)],
    ],
  };
}

/** The forecast with a note below it, alone in its row. */
function withNote(note: string): Spec {
  return { Forecast: [...forecast('Growth', (col) => `=${col}2*1.1`).Forecast, [note]] };
}

/**
 * The input runs found when the cells marked 1 in a grid from B2 are typed
 * over (1 becomes 2); cells marked 0 hold 0 both times.
 */
async function inputRuns(marked: number[][]): Promise<string[]> {
  const grid = (value: number): Spec => ({
    Inputs: [
      ['Item', 'A', 'B', 'C'],
      ...marked.map((row, i) => [`Line ${i + 1}`, ...row.map((mark) => mark * value)]),
    ],
  });
  const d = diffWorkbooks(await model(grid(1)), await model(grid(2)));
  return sheetDiffNamed(d, 'Inputs')
    .runs.filter((run) => run.type === 'input')
    .map((run) => run.range);
}

describe('row alignment', () => {
  const before = forecast('Growth', (col) => `=${col}2*1.1`);
  /** every growth formula rewritten, and a new row added right after it */
  const rewritten = (label: string): Spec => {
    const spec = forecast(label, (col) => `=${col}2*1.2+5`);
    spec.Forecast.push(['Costs', ...MONTHS.map((_, i) => i + 1)]);
    return spec;
  };

  it('pairs a row whose formulas were all rewritten when its label stayed the same', async () => {
    const d = diffWorkbooks(await model(before), await model(rewritten('Growth')));
    const sheet = sheetDiffNamed(d, 'Forecast');
    expect(sheet.counts.rowsDeleted).toBe(0);
    // the row below the data was added at the end (the tenth review, must 5)
    expect(sheet.counts.rowsInserted).toBe(0);
    expect(sheet.counts.rowsAdded).toBe(1);
    expect(sheet.structural).toEqual([
      expect.objectContaining({ kind: 'row-inserted', index: 4, label: 'Costs', atEnd: true }),
    ]);
    expect(sheet.counts.formula).toBe(12);
  });

  it('treats the same rewrite under a new label as one row deleted and two inserted', async () => {
    const d = diffWorkbooks(await model(before), await model(rewritten('Growth rate')));
    const sheet = sheetDiffNamed(d, 'Forecast');
    expect(sheet.counts.rowsDeleted).toBe(1);
    // the relabelled row and Costs come after the last row both share: added at the end
    expect(sheet.counts.rowsInserted).toBe(0);
    expect(sheet.counts.rowsAdded).toBe(2);
  });

  it('pairs a note that is the only cell of its row with an edited note in the same place', async () => {
    const d = diffWorkbooks(
      await model(withNote('Figures in USD thousands')),
      await model(withNote('Figures in EUR millions')),
    );
    const sheet = sheetDiffNamed(d, 'Forecast');
    expect(sheet.counts.rowsDeleted).toBe(0);
    expect(sheet.counts.rowsInserted).toBe(0);
    expect(sheet.changes.map((c) => `${c.type}:${c.newAddr}`)).toEqual(['input:A4']);
  });
});

describe('change runs', () => {
  it('groups a formula rewritten across a row into one run named after the row', async () => {
    const d = diffWorkbooks(
      await model(forecast('Growth', (col) => `=${col}2*1.1`)),
      await model(forecast('Growth', (col) => `=${col}2*1.2`)),
    );
    const runs = sheetDiffNamed(d, 'Forecast').runs.filter((run) => run.type === 'formula');
    expect(runs).toEqual([
      expect.objectContaining({ range: 'B3:M3', count: 12, label: 'Growth', first: 0 }),
    ]);
  });

  it('keeps adjacent cells that changed in different ways in separate runs', async () => {
    const after = forecast('Growth', (col) => (col === 'G' ? '=G2*2' : `=${col}2*1.2`));
    const d = diffWorkbooks(
      await model(forecast('Growth', (col) => `=${col}2*1.1`)),
      await model(after),
    );
    const ranges = sheetDiffNamed(d, 'Forecast')
      .runs.filter((run) => run.type === 'formula')
      .map((run) => run.range);
    expect(ranges).toEqual(['B3:F3', 'G3', 'H3:M3']);
  });

  it('splits a block that is not a rectangle along whichever direction gives fewer runs', async () => {
    // a row and one cell below it: two runs by rows, three by columns
    expect(
      await inputRuns([
        [1, 1, 1],
        [1, 0, 0],
      ]),
    ).toEqual(['B2:D2', 'B3']);
    // a column and one cell beside it: two runs by columns, three by rows
    expect(
      await inputRuns([
        [1, 1, 0],
        [1, 0, 0],
        [1, 0, 0],
      ]),
    ).toEqual(['B2:B4', 'C2']);
  });
});
