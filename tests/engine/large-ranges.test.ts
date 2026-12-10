/**
 * One large range stopped the recalculation of a whole workbook (the ninth
 * review, item 5): SUM(B1:B1048576) put the workbook over the formula budget,
 * and the edit's own C1 = A1*2 was written stale, unmarked; a SUMIFS over
 * two whole columns on each of 2,100 rows did the same.
 * (i) Over the budget, every formula a change reaches is marked.
 * (ii) A range written out past the data is cut there, as a whole column is,
 *      where the cut cannot change a value.
 * (iii) A range many formulas read alike is counted at its time cost, so
 *      per-row SUMIFS and lookups over whole columns are recalculated for a
 *      few thousand rows; and the merge's interactions are found from the
 *      areas formulas read, which no budget stops.
 */
import { describe, expect, it } from 'vitest';
import { findInteractions } from '../../src/engine/xlsx/deps';
import { FORMULA_WORK_BUDGET } from '../../src/engine/xlsx/formula';
import { extentOf, recalcModel, recalcWork, withRangesCut } from '../../src/engine/xlsx/recalc';
import {
  cellKey,
  type CellModel,
  type CellValue,
  type Workbook,
} from '../../src/engine/xlsx/types';

type Cells = Array<[string, CellValue] | [string, CellValue, string]>;

function book(cells: Cells): Workbook {
  const out: Record<string, CellModel> = {};
  let rows = 1;
  let cols = 1;
  for (const [a1, value, formula] of cells) {
    const match = /^([A-Z]+)(\d+)$/.exec(a1);
    if (!match) throw new Error(a1);
    const c = [...match[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
    const r = Number(match[2]);
    out[cellKey(r, c)] = formula ? { r, c, value, formula } : { r, c, value };
    rows = Math.max(rows, r);
    cols = Math.max(cols, c);
  }
  return {
    sheets: [{ name: 'S', rowCount: rows, colCount: cols, cells: out }],
    date1904: false,
    precisionAsDisplayed: false,
    tables: [],
  };
}

/** The model with a cell set to a value, and the change to give recalcModel. */
function typed(model: Workbook, a1: string, value: CellValue) {
  const next = structuredClone(model);
  const match = /^([A-Z]+)(\d+)$/.exec(a1);
  if (!match) throw new Error(a1);
  const c = [...match[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const r = Number(match[2]);
  next.sheets[0].cells[cellKey(r, c)] = { r, c, value };
  return { model: next, changed: [{ sheet: 'S', r, c }] };
}

const valueAt = (model: Workbook, r: number, c: number) => model.sheets[0].cells[cellKey(r, c)];

describe('one large range', () => {
  it('(i) beyond the budget, every formula a change reaches is marked, never written stale unmarked', () => {
    // COUNTBLANK counts the empty cells, so its range is not cut: beyond the budget
    const before = book([
      ['A1', 1],
      ['B1', 10],
      ['C1', 2, 'A1*2'],
      ['D1', 1048575, 'COUNTBLANK(B1:B1048576)'],
      ['E1', 3, 'C1+1'],
      ['F1', 7, 'B1-3'],
    ]);
    expect(recalcWork(before)?.work ?? Infinity).toBeGreaterThan(FORMULA_WORK_BUDGET);
    const { model, changed } = typed(before, 'A1', 5);
    const result = recalcModel(model, { changed });
    expect(result.notice).toBeDefined();
    const stale = (result.stale ?? []).map((pos) => `${pos.r}:${pos.c}`).toSorted();
    // C1 reads A1, E1 reads C1; D1 and F1 read nothing A1 feeds
    expect(stale).toEqual(['1:3', '1:5']);
    expect(valueAt(result.model, 1, 3)?.stale).toBe(true);
    expect(valueAt(result.model, 1, 6)?.stale).toBeUndefined();
  });

  it('(ii) a sum to the bottom of the sheet no longer stops the workbook', () => {
    for (const range of ['B1:B1048576', 'B2:B1048576', 'B1:B100000']) {
      const before = book([
        ['A1', 1],
        ['B1', 10],
        ['B2', 20],
        ['C1', 2, 'A1*2'],
        ['D1', 30, `SUM(${range})`],
      ]);
      const { model, changed } = typed(before, 'A1', 5);
      const result = recalcModel(model, { changed });
      expect(result.notice, range).toBeUndefined();
      expect(valueAt(result.model, 1, 3)?.value, range).toBe(10);
      const again = typed(before, 'B2', 25);
      const summed = recalcModel(again.model, { changed: again.changed });
      expect(valueAt(summed.model, 1, 4)?.value, range).toBe(range.startsWith('B1') ? 35 : 25);
    }
  });

  it('(ii) a range is cut only where the cut cannot change a value', () => {
    const extent = { rows: 100, cols: 10 };
    // a whole argument of a function skipping empty cells: cut
    expect(withRangesCut('SUM(B1:B1048576)', extent)).toBe('SUM(B1:B100)');
    expect(withRangesCut("SUM('My S'!$B$2:$B$1048576)+1", extent)).toBe("SUM('My S'!B2:B100)+1");
    expect(withRangesCut('SUMPRODUCT(B2:B1048576,C2:C1048576)', extent)).toBe(
      'SUMPRODUCT(B2:B100,C2:C100)',
    );
    expect(withRangesCut('SUMIFS(B1:B500,A1:A500,"x")', extent)).toBe(
      'SUMIFS(B1:B100,A1:A100,"x")',
    );
    expect(withRangesCut('MAX(A1:XFD1)', extent)).toBe('MAX(A1:J1)');
    // left as they are: how many or where the cells are counts, or the cut would change a shape
    for (const formula of [
      'COUNTBLANK(B1:B1048576)',
      'ROWS(B1:B1048576)',
      'INDEX(B1:B1048576,200)',
      'MATCH(0,B1:B1048576,0)',
      'AVERAGE(B1:B1048576+0)',
      'SUMPRODUCT(B1:B1048575,C2:C1048576)',
      'SUMPRODUCT(B1:B1048576,C1:C1048576*2)',
      'SUM(B1:B1048576)+ROWS(C1:C1048576)',
      'SUM(B1:B50)',
      'SUM(B:B)',
    ])
      expect(withRangesCut(formula, extent), formula).toBe(formula);
    expect(extentOf(book([['C7', 1]]))).toEqual({ rows: 7, cols: 3 });
  });

  it('(iii) a SUMIFS over whole columns on each of 2,100 rows is recalculated', () => {
    const N = 2_100;
    const cells: Cells = [];
    const total = (key: number) =>
      Array.from({ length: N }, (_, i) => i + 1).filter((r) => r % 50 === key).length;
    for (let r = 1; r <= N; r++)
      cells.push(
        [`A${r}`, `k${r % 50}`],
        [`B${r}`, 1],
        [`C${r}`, total(r % 50), `SUMIFS($B:$B,$A:$A,A${r})`],
      );
    const before = book(cells);
    expect(recalcWork(before)?.work ?? Infinity).toBeLessThan(FORMULA_WORK_BUDGET);
    const { model, changed } = typed(before, 'B50', 2);
    const result = recalcModel(model, { changed });
    expect(result.notice).toBeUndefined();
    expect(result.stale).toBeUndefined();
    expect(valueAt(result.model, 50, 3)?.value).toBe(total(0) + 1);
    expect(valueAt(result.model, 100, 3)?.value).toBe(total(0) + 1);
    expect(valueAt(result.model, 51, 3)?.value).toBe(total(1));
    // and a change on one side feeding the other's is found, from the areas read
    const found = findInteractions(model, {
      main: [{ sheet: 'S', r: 50, c: 2 }],
      branch: [{ sheet: 'S', r: 100, c: 3 }],
    });
    expect(found.map((one) => `${one.from.addr}>${one.to.addr}`)).toEqual(['B50>C100']);
  }, 60_000);
});
