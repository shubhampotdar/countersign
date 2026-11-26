import { describe, expect, it } from 'vitest';
import { makeXlsx, model, type Spec } from './helpers';
import { diffWorkbooks } from '../src/engine/xlsx/diff';
import { mergeWorkbooks } from '../src/engine/xlsx/merge';
import { writeMergedXlsx, applyEdits } from '../src/engine/xlsx/write';
import { parseXlsx } from '../src/engine/xlsx/parse';
import { cellKey } from '../src/engine/xlsx/types';
import ExcelJS from 'exceljs';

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

function cellOf(m: Awaited<ReturnType<typeof model>>, sheet: string, addr: string) {
  const s = m.sheets.find((x) => x.name === sheet)!;
  const col = addr.charCodeAt(0) - 64;
  const row = parseInt(addr.slice(1), 10);
  return s.cells[cellKey(row, col)];
}

describe('spreadsheet diff', () => {
  it('row insertion: shifted references are not changes, only the inserted row and recalculated totals', async () => {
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
    const rr = d.sheets.find((s) => s.newName === 'Rent Roll')!;
    expect(rr.counts.rowsInserted).toBe(1);
    expect(rr.structural[0]).toMatchObject({ kind: 'row-inserted', index: 4, label: 'Hooli' });
    expect(rr.counts.formula).toBe(0);
    expect(rr.counts.input).toBe(0);
    // SF total, rent total and net-of-vacancy are recalculated only
    expect(rr.changes.map((c) => `${c.type}:${c.newAddr}`).sort()).toEqual(['recalc:B7', 'recalc:D7', 'recalc:D8']);
    expect(d.summary).toBe('3 cells changed on 1 sheet: 3 recalculated; 1 row inserted');
  });

  it('classifies an input change and its downstream recalculation separately', async () => {
    const after = clone(BASE);
    after['Rent Roll'][2][2] = 29; // Northwind rent/SF
    const d = diffWorkbooks(await model(BASE), await model(after));
    const rr = d.sheets.find((s) => s.newName === 'Rent Roll')!;
    const byType = (t: string) => rr.changes.filter((c) => c.type === t).map((c) => c.newAddr);
    expect(byType('input')).toEqual(['C3']);
    expect(byType('formula')).toEqual([]);
    expect(byType('recalc').sort()).toEqual(['D3', 'D6', 'D7']);
    expect(rr.changes.find((c) => c.newAddr === 'C3')!.label).toBe('Northwind · Rent/SF');
  });

  it('detects a formula change and a formula overwritten with a hardcoded number', async () => {
    const after = clone(BASE);
    after['Rent Roll'][1][3] = '=B2*C2*1.1';
    after['Rent Roll'][3][3] = 192000; // was =B4*C4
    const d = diffWorkbooks(await model(BASE), await model(after));
    const rr = d.sheets.find((s) => s.newName === 'Rent Roll')!;
    const f = rr.changes.filter((c) => c.type === 'formula');
    expect(f.map((c) => c.newAddr)).toEqual(['D2', 'D4']);
    expect(f[1].hardcoded).toBe(true);
    expect(f[0].before?.formula).toBe('B2*C2');
    expect(f[0].after?.formula).toBe('B2*C2*1.1');
  });

  it('detects column insertion and sheet rename', async () => {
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
    const rr = d.sheets.find((s) => s.newName === 'Rent Roll')!;
    expect(rr.counts.colsInserted).toBe(1);
    expect(rr.counts.formula).toBe(0);
    expect(rr.counts.input).toBe(0);
    expect(d.counts.sheetsRenamed).toBe(1);
    expect(d.sheets.find((s) => s.status === 'renamed')).toMatchObject({ oldName: 'Assumptions', newName: 'Inputs' });
  });
});

describe('spreadsheet three-way merge', () => {
  it('merges non-overlapping changes automatically (including a row insertion)', async () => {
    const main = clone(BASE);
    main.Assumptions[3][1] = 0.061; // interest rate
    const branch = clone(BASE);
    branch['Rent Roll'].splice(3, 0, ['Hooli', 2000, 40, '=B4*C4']);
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
    const rr = r.model.sheets.find((s) => s.name === 'Rent Roll')!;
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
    const B = await model(BASE), M = await model(main), T = await model(branch);
    const r = mergeWorkbooks(B, M, T);
    expect(r.conflicts).toHaveLength(1);
    const c = r.conflicts[0];
    expect(c).toMatchObject({ kind: 'cell', sheet: 'Assumptions', location: 'B4', label: 'Interest rate · Value' });
    expect(c.base?.text).toBe('0.065');
    expect(c.main?.text).toBe('0.061');
    expect(c.branch?.text).toBe('0.0625');
    expect(r.unresolved).toHaveLength(1);
    const r2 = mergeWorkbooks(B, M, T, { [c.id]: 'branch' });
    expect(r2.unresolved).toHaveLength(0);
    expect(cellOf(r2.model, 'Assumptions', 'B4').value).toBe(0.0625);
    const r3 = mergeWorkbooks(B, M, T, { [c.id]: 'custom:6.2%' });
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
    const B = await model(BASE), M = await model(main), T = await model(branch);
    const r = mergeWorkbooks(B, M, T);
    expect(r.conflicts).toHaveLength(1);
    expect(r.conflicts[0]).toMatchObject({ kind: 'row-delete-edit', sheet: 'Rent Roll', label: 'Northwind' });
    // accept the deletion
    const del = mergeWorkbooks(B, M, T, { [r.conflicts[0].id]: 'delete' });
    const rrDel = del.model.sheets.find((s) => s.name === 'Rent Roll')!;
    expect(rrDel.cells[cellKey(3, 1)].value).toBe('Globex');
    expect(rrDel.cells[cellKey(5, 4)].formula).toBe('SUM(D2:D4)');
    // keep the row with the draft's edit
    const keep = mergeWorkbooks(B, M, T, { [r.conflicts[0].id]: 'keep' });
    const rrKeep = keep.model.sheets.find((s) => s.name === 'Rent Roll')!;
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
    const r = mergeWorkbooks(await model(BASE), await model(mainNoAssumptions), await model(branch));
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
    const bufs = { base: await makeXlsx(BASE), main: await makeXlsx(main), branch: await makeXlsx(branch) };
    const r = mergeWorkbooks(await parseXlsx(bufs.base), await parseXlsx(bufs.main), await parseXlsx(bufs.branch));
    const out = await writeMergedXlsx(r.model, r.plan, bufs);
    // re-open with ExcelJS directly (independent of our parser)
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(out as unknown as ExcelJS.Buffer);
    expect(wb.worksheets.map((w) => w.name)).toEqual(['Assumptions', 'Rent Roll']);
    const rr = wb.getWorksheet('Rent Roll')!;
    expect(rr.getCell('A4').value).toBe('Hooli');
    expect(rr.getCell('D7').formula).toBe('SUM(D2:D6)');
    expect(rr.getCell('D7').result).toBe(936000);
    expect(rr.getCell('D8').formula).toBe('D7*(1-Assumptions!B3)');
    expect(rr.getCell('A1').font?.bold).toBe(true); // header style survived the rebuild
    expect(wb.getWorksheet('Assumptions')!.getCell('B4').value).toBe(0.061);
    // and our own parser agrees
    const again = await parseXlsx(out);
    expect(diffWorkbooks(r.model, again).summary).toBe('No changes');
  });

  it('applies in-browser edits (cell edit and row insertion) and recalculates', async () => {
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
