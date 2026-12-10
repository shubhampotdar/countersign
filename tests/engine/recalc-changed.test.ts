/**
 * Recalculating only what a change feeds: a formula no changed cell reaches
 * keeps the value Excel stored, because the engine does not compute all of
 * Excel the way Excel does. The stored values below are deliberately ones the
 * engine would not compute (99 for 5*2), standing in for those differences.
 */
import { describe, expect, it } from 'vitest';
import { changedFromMain } from '../../src/engine/xlsx/changed';
import type { MergePlan, Origin } from '../../src/engine/xlsx/plan';
import { recalcModel as recalcWorkbook } from '../../src/engine/xlsx/recalc';
import type { CellModel, WorkbookModel } from '../../src/engine/xlsx/types';
import { complete } from '../../src/engine/xlsx/types';

/** The recalculation, on a model built here completed as absent fields mean (types.ts `complete`). */
const recalcModel = (
  given: Parameters<typeof complete>[0],
  options?: Parameters<typeof recalcWorkbook>[1],
) => recalcWorkbook(complete(given), options);

type Cell = Pick<CellModel, 'value' | 'formula'>;

/** A one-sheet workbook from `{ A1: cell }`, columns A and B only. */
function book(cells: Record<string, Cell>): WorkbookModel {
  const model: WorkbookModel['sheets'][number] = { name: 'S', rowCount: 0, colCount: 0, cells: {} };
  for (const [addr, cell] of Object.entries(cells)) {
    const c = addr.charCodeAt(0) - 64;
    const r = Number(addr.slice(1));
    model.cells[`${r}:${c}`] = { r, c, ...cell };
    model.rowCount = Math.max(model.rowCount, r);
    model.colCount = Math.max(model.colCount, c);
  }
  return { sheets: [model] };
}

const origin = (main: number | undefined): Origin => (main === undefined ? {} : { main });

/** A plan whose rows came from Main's `rows` (undefined: a row Main does not have). */
function plan(rows: Array<number | undefined>): MergePlan {
  return {
    sheets: [
      {
        name: 'S',
        kind: 'three-way',
        mainName: 'S',
        rows: rows.map(origin),
        cols: [1, 2].map(origin),
        styleFrom: {},
      },
    ],
  };
}

const valueAt = (model: WorkbookModel, r: number, c: number): unknown =>
  model.sheets[0].cells[`${r}:${c}`]?.value;

describe('recalculating only what a change feeds', () => {
  const main = book({ A1: { value: 5 }, B1: { formula: 'A1*2', value: 99 } });

  it('keeps the stored value of a formula nothing changed feeds', () => {
    expect(valueAt(recalcModel(main, { changed: [] }).model, 1, 2)).toBe(99);
    // without the option every formula takes the engine's value, as before
    expect(valueAt(recalcModel(main).model, 1, 2)).toBe(10);
  });

  it('recomputes a formula a changed cell feeds, directly or not', () => {
    const model = book({
      A1: { value: 6 },
      B1: { formula: 'A1*2', value: 99 },
      B2: { formula: 'B1+1', value: 99 },
    });
    const changed = changedFromMain(model, plan([1, 2]), main);
    expect(changed).toEqual([
      { sheet: 'S', r: 1, c: 1 },
      { sheet: 'S', r: 2, c: 2 },
    ]);
    const out = recalcModel(model, { changed }).model;
    expect([valueAt(out, 1, 2), valueAt(out, 2, 2)]).toEqual([12, 13]);
  });

  it('recomputes a formula that is itself new, though what it reads is not', () => {
    const model = book({ A1: { value: 5 }, B1: { formula: 'A1*3', value: 99 } });
    const out = recalcModel(model, { changed: changedFromMain(model, plan([1]), main) }).model;
    expect(valueAt(out, 1, 2)).toBe(15);
  });

  it('counts a cell Main held and the result leaves empty as changed', () => {
    const before = book({
      A1: { value: 5 },
      A2: { value: 1 },
      B1: { formula: 'A1+A2', value: 99 },
    });
    const model = book({ A1: { value: 5 }, B1: { formula: 'A1+A2', value: 99 } });
    expect(changedFromMain(model, plan([1, 2]), before)).toEqual([{ sheet: 'S', r: 2, c: 1 }]);
    expect(valueAt(recalcModel(model, { changed: [{ sheet: 'S', r: 2, c: 1 }] }).model, 1, 2)).toBe(
      5,
    );
  });

  it('keeps Excel’s value of a formula whose text only moved with an inserted row', () => {
    // nothing a move can change feeds it, so the value Excel stored stays, even where the
    // engine's calculator would differ (fifth review, guard E: AND of an empty cell)
    const model = book({ A2: { value: 5 }, B2: { formula: 'A2*2', value: 99 } });
    const changed = changedFromMain(model, plan([undefined, 1]), main);
    expect(changed).toEqual([]);
    expect(valueAt(recalcModel(model, { changed }).model, 2, 2)).toBe(99);
  });

  it('recomputes a moved formula a move can change: a position function', () => {
    // ROW() changes value with no change of text (third review, item 3)
    const model = book({ A2: { value: 5 }, B2: { formula: 'ROW()', value: 1 } });
    const before = book({ A1: { value: 5 }, B1: { formula: 'ROW()', value: 1 } });
    const changed = changedFromMain(model, plan([undefined, 1]), before);
    expect(changed).toEqual([{ sheet: 'S', r: 2, c: 2 }]);
    expect(valueAt(recalcModel(model, { changed }).model, 2, 2)).toBe(2);
  });

  it('recomputes a moved formula when the result dropped one of Main’s rows', () => {
    const before = book({
      A1: { value: 1 },
      A2: { value: 2 },
      A3: { value: 3 },
      B3: { formula: 'SUM(A1:A3)', value: 6 },
    });
    // row 2 dropped: the sum's range is one shorter, by text the same as moved
    const model = book({
      A1: { value: 1 },
      A2: { value: 3 },
      B2: { formula: 'SUM(A1:A2)', value: 6 },
    });
    const changed = changedFromMain(model, plan([1, 3]), before);
    expect(changed).toContainEqual({ sheet: 'S', r: 2, c: 2 });
    expect(valueAt(recalcModel(model, { changed }).model, 2, 2)).toBe(4);
  });

  it('keeps the stored value of a formula the engine cannot read, even when recalculating everything', () => {
    // references into a table, and a function saved with Excel's prefix (real-files: StructuredReferences.xlsx, xlookup.xlsx)
    const model = book({
      A1: { value: 5 },
      B1: { formula: 'SUM(Prices[Amount])', value: 209 },
      B2: { formula: '_xlfn.XLOOKUP(A1,A1:A1,A1:A1)', value: 5 },
    });
    const out = recalcModel(model).model;
    expect([valueAt(out, 1, 2), valueAt(out, 2, 2)]).toEqual([209, 5]);
  });
});
