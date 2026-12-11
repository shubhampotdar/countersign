/**
 * A formula a change may feed that the engine cannot compute keeps Excel's
 * value and never looks current: it is marked not recalculated, a notice
 * names it, the diff lists it and the checks that read values do not run
 * (third review, items 4 and 5). Formulas through defined names are computed.
 */
import { describe, expect, it } from 'vitest';
import { xlsxChecks } from '../../src/engine/checks/xlsx-checks';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { makeXlsx } from '../helpers';
import { recalcModel as recalcWorkbook } from '../../src/engine/xlsx/recalc';
import type { CellModel, WorkbookModel } from '../../src/engine/xlsx/types';
import { complete } from '../../src/engine/xlsx/types';

/** The recalculation, on a model built here completed as absent fields mean (types.ts `complete`). */
const recalcModel = (
  given: Parameters<typeof complete>[0],
  options?: Parameters<typeof recalcWorkbook>[1],
) => recalcWorkbook(complete(given), options);

function book(cells: CellModel[], names?: WorkbookModel['names']): WorkbookModel {
  const sheet = { name: 'S', rowCount: 3, colCount: 3, cells: {} as Record<string, CellModel> };
  for (const cell of cells) sheet.cells[`${cell.r}:${cell.c}`] = cell;
  return names ? { sheets: [sheet], names } : { sheets: [sheet] };
}

const A1 = { sheet: 'S', r: 1, c: 1 };
const at = (model: WorkbookModel, key: string) => model.sheets[0].cells[key];

describe('recalculating what a change may feed', () => {
  it('computes a formula through a defined name, a sheet’s own name included', () => {
    for (const scope of [undefined, 'S']) {
      const model = book(
        [
          { r: 1, c: 1, value: 5 },
          { r: 1, c: 2, formula: 'Rate*10', value: 10 },
          { r: 1, c: 3, formula: 'IFERROR(Rate*2,0)', value: 2 },
        ],
        [{ name: 'Rate', formula: 'S!$A$1', ...(scope ? { scope } : {}) }],
      );
      const out = recalcModel(model, { changed: [A1] });
      expect([at(out.model, '1:2').value, at(out.model, '1:3').value]).toEqual([50, 10]);
      expect(out.stale).toBeUndefined();
    }
  });

  it.each([
    ['INDIRECT', 'INDIRECT("A1")*2'],
    // one a list function reads whole is computed, written out over its sheets (three-d.test.ts)
    ['a 3D reference', 'S:S!A1*2'],
    // one the engine has (XLOOKUP) is computed, its prefix taken off (stored-form.test.ts)
    ['an _xlfn. function the engine does not have', '_xlfn.CONCAT(A1,"x")'],
    ['a table reference', 'SUM(T1[Amount])'],
  ])('keeps Excel’s value of %s a change may feed, marked, and says so', (_what, formula) => {
    const model = book([
      { r: 1, c: 1, value: 5 },
      { r: 1, c: 2, formula, value: 2 },
    ]);
    const out = recalcModel(model, { changed: [A1] });
    expect(at(out.model, '1:2')).toMatchObject({ value: 2, stale: true });
    expect(out.stale).toEqual([{ sheet: 'S', r: 1, c: 2 }]);
  });

  it('keeps Excel’s value of an array formula, marked, rather than a wrong one shown as current', () => {
    const model = book([
      { r: 1, c: 1, value: 5 },
      { r: 2, c: 1, value: 2 },
      { r: 3, c: 1, value: 3 },
      { r: 1, c: 2, formula: 'SUM(A1:A3*2)', value: 12, array: true },
    ]);
    const out = recalcModel(model, { changed: [A1] });
    expect(at(out.model, '1:2')).toMatchObject({ value: 12, stale: true });
  });

  it('marks nothing when no change feeds it', () => {
    const model = book([
      { r: 1, c: 1, value: 5 },
      { r: 1, c: 2, formula: 'INDIRECT("A1")*2', value: 2 },
    ]);
    expect(recalcModel(model, { changed: [] }).stale).toBeUndefined();
  });

  it('shows the mark in the diff, a notice naming the cell, and value checks not run', () => {
    const before = book([
      { r: 1, c: 1, value: 1 },
      { r: 1, c: 2, formula: 'INDIRECT("A1")*2', value: 2 },
    ]);
    const after = recalcModel(
      book([
        { r: 1, c: 1, value: 5 },
        { r: 1, c: 2, formula: 'INDIRECT("A1")*2', value: 2 },
      ]),
      { changed: [A1] },
    ).model;
    const diff = diffWorkbooks(before, after);
    expect(diff.notRecalculated).toEqual(['S!B1']);
    expect(diff.notices).toContainEqual(
      expect.stringMatching(/^1 formula may be out of date.*\(S!B1\)/),
    );
    const errors = xlsxChecks.find((check) => check.key === 'xlsx.formula-errors');
    const outcome = errors?.run({ base: before, head: after, diff } as never);
    expect(outcome).toMatchObject({ status: 'not-run' });
    expect((outcome as { summary: string }).summary).toContain('S!B1');
  });

  it('lists the cells in the write’s outcome, since a stored file read again cannot tell', async () => {
    const file = await makeXlsx({ S: [[1, '=INDIRECT("A1")*2', '=A1*3']] });
    const out = await applyEditsDetailed(file, [
      { kind: 'set', sheet: 'S', addr: 'A1', input: '5' },
    ]);
    expect(out.notRecalculated).toEqual(['S!B1']);
    // INDIRECT may read any cell, so any change feeds it; a workbook without one has nothing to list
    const plain = await makeXlsx({ S: [[1, '=A1*3']] });
    const again = await applyEditsDetailed(plain, [
      { kind: 'set', sheet: 'S', addr: 'A1', input: '5' },
    ]);
    expect(again.notRecalculated).toBeUndefined();
  });
});
