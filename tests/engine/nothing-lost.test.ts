/**
 * A write that loses parts says so (third review, item 11): the rebuild
 * writer names what it dropped in its notices, which the merge preview shows,
 * and the built-in check "Nothing is lost in writing" fails for it.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { xlsxChecks } from '../../src/engine/checks/xlsx-checks';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { lostParts, partInventory } from '../../src/engine/xlsx/parts';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { makeXlsx, must } from '../helpers';
import { applyEdit } from './builders/edits';

const real = (name: string): Buffer => readFileSync(join(__dirname, '../fixtures/real/xlsx', name));

const nothingLost = must(
  xlsxChecks.find((check) => check.key === 'xlsx.nothing-lost'),
  'the check',
);
const checkOf = (base: WorkbookModel, head: WorkbookModel) =>
  nothingLost.run({ kind: 'xlsx', base, head, diff: { sheets: [] } as never });

describe('counting what a package holds beyond its cells', () => {
  it('counts parts by kind and names the ones fewer after', () => {
    const before = partInventory([
      'xl/charts/chart1.xml',
      'xl/charts/chart2.xml',
      'xl/charts/_rels/chart1.xml.rels',
      'xl/pivotTables/pivotTable1.xml',
      'xl/vbaProject.bin',
      'xl/worksheets/sheet1.xml',
    ]);
    expect(before).toEqual({ charts: 2, 'pivot tables': 1, 'macro projects': 1 });
    expect(lostParts(before, { charts: 1, 'macro projects': 1 })).toEqual([
      '1 chart',
      '1 pivot table',
    ]);
    expect(lostParts(before, before)).toEqual([]);
  });
});

describe('a row edit the rebuild writer writes', () => {
  const buf = real('simple-monthly-budget.xlsx');

  it('names what it lost, and the check fails', async () => {
    const base = await parseXlsx(buf);
    const sheet = base.sheets[0].name;
    const out = await applyEditsDetailed(buf, [{ kind: 'insertRow', sheet, row: 2 }]);
    expect(out.writer).toBe('rebuild');
    expect(out.reason).toMatch(/^rows moved on .*, which has Excel tables$/);
    expect(out.lost).toEqual(['1 chart', '1 drawing', '2 Excel tables']);
    expect(out.notices).toContainEqual(
      expect.stringContaining(
        'It does not have 1 chart, 1 drawing and 2 Excel tables that the file before this edit has',
      ),
    );
    const outcome = checkOf(base, await parseXlsx(out.buffer));
    expect(outcome.status).toBe('failed');
    expect(outcome.summary).toContain('1 chart, 1 drawing and 2 Excel tables');
  });

  it('passes when the patch writer kept everything', async () => {
    const charts = real('WithThreeCharts.xlsx');
    const base = await parseXlsx(charts);
    const out = await applyEditsDetailed(charts, [
      { kind: 'insertRow', sheet: base.sheets[0].name, row: 2 },
    ]);
    expect(out.writer).toBe('patch');
    expect(checkOf(base, await parseXlsx(out.buffer)).status).toBe('passed');
  });

  it('does not run on a model that was not read from a file', async () => {
    const base = await parseXlsx(buf);
    expect(checkOf(base, { sheets: base.sheets }).status).toBe('not-run');
  });
});

describe('a merge the rebuild writer writes', () => {
  it('names the lost parts in the notices the merge preview shows', async () => {
    const buf = real('WithThreeCharts.xlsx');
    const model = await parseXlsx(buf);
    // a sheet deleted on the draft: the patch writer cannot add or remove sheets
    const branch = applyEdit(model, { kind: 'deleteSheet', sheet: model.sheets.length - 1 });
    const merged = xlsxEngine.merge(model, model, branch, {});
    const out = await merged.write({ base: buf, main: buf, branch: buf });
    expect(out.writer).toBe('rebuild');
    expect(out.notices.join(' ')).toMatch(/It does not have .*charts? .*that Main’s file has/);
    expect(checkOf(model, await parseXlsx(out.buffer)).status).toBe('failed');
  });
});

describe('a column the draft appended', () => {
  it('is written by the patch writer, which keeps every part, and checks clean', async () => {
    const files = {
      base: await makeXlsx({
        S: [
          ['Item', 'Q1'],
          ['Rent', 10],
        ],
      }),
      main: await makeXlsx({
        S: [
          ['Item', 'Q1'],
          ['Rent', 12],
        ],
      }),
      branch: await makeXlsx({
        S: [
          ['Item', 'Q1', 'Q2'],
          ['Rent', 10, '=B2*2'],
        ],
      }),
    };
    const [base, main, branch] = await Promise.all([
      parseXlsx(files.base),
      parseXlsx(files.main),
      parseXlsx(files.branch),
    ]);
    const merged = xlsxEngine.merge(base, main, branch, {});
    const out = await merged.write(files);
    expect(out.reason).toBeUndefined();
    expect(out.writer).toBe('patch');
    const written = await parseXlsx(out.buffer);
    expect(written.sheets[0].cells['2:3']).toMatchObject({ formula: 'B2*2', value: 24 });
    expect(merged.selfCheck(written).residue).toEqual([]);
  });
});
