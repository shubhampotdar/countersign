/**
 * The recalculation budget counts what costs (the tenth review, should 1).
 * A range many formulas read costs the calculation engine one vertex and,
 * per call, what the function reading it was measured to cost (an INDEX
 * less than a SUMIFS); a range one row longer than one already read costs
 * its new row (a running total); an operation evaluating the workbook more
 * often than an edit (a merge, four times) has the budget shared out. Each
 * of the six ordinary shapes stops at a size limitations.md gives and the
 * bar runs (benchmarks/engine/recalc-shapes.ts `edge`): this file holds the
 * page to them.
 *
 * It sits with the command line's tests because it builds the bar's shapes,
 * which only the command line's project compiles with its tests.
 *
 * And a table's structured references are given to the calculation engine
 * as the cells they read, so a table with a totals row is recalculated.
 */
import { checkMergeBudget, DEFAULT_LIMITS, MergeBudgetError } from '../../src/engine/common/limits';
import { describe, expect, it, vi } from 'vitest';
import { RECALC_SHAPES } from '../../benchmarks/engine/recalc-shapes';
import { quoteSheetName, toA1 } from '../../src/engine/xlsx/a1';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { RECALC_SKIPPED, recalcNotice, withTablesWritten } from '../../src/engine/xlsx/recalc';
import type { TableRange } from '../../src/engine/xlsx/types';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';

// whole workbooks recalculated, seconds each on a quiet machine: room for a loaded one
vi.setConfig({ testTimeout: 120_000 });

/** A cell of a written workbook: its value, or "marked" when it keeps Excel's and is named. */
async function written(
  out: { buffer: Buffer; notRecalculated?: string[] },
  sheet: number,
  addr: string,
): Promise<unknown> {
  const model = await parseXlsx(out.buffer);
  const name = model.sheets[sheet].name;
  if (out.notRecalculated?.includes(`${quoteSheetName(name)}!${addr}`)) return 'marked';
  return Object.values(model.sheets[sheet].cells).find((cell) => toA1(cell.r, cell.c) === addr)
    ?.value;
}

const edited = (name: string, n: number) => {
  const shape = RECALC_SHAPES[name];
  return applyEditsDetailed(shape.build('base', n), [{ kind: 'set', ...shape.edit }]);
};

describe('the review’s shapes are recalculated, and right', () => {
  it('a 12-month INDEX/MATCH grid of 500 rows (6,000 formulas reading three ranges)', async () => {
    // S1!C11 is key a10's second month; the report lists keys from the last, so a10 is row 492
    const out = await edited('grid', 500);
    expect(out.notices.join(' ')).not.toContain(RECALC_SKIPPED);
    expect(await written(out, 1, 'C492')).toBe(-1);
    expect(await written(out, 1, 'C491')).toBe(1102);
  });

  it('a running total over 20,000 rows', async () => {
    // A5 was 5; it becomes 1,000; the total at row 20,000 was 90,000
    const out = await edited('running', 20_000);
    expect(out.notices.join(' ')).not.toContain(RECALC_SKIPPED);
    expect(await written(out, 0, 'B4')).toBe(10);
    expect(await written(out, 0, 'B5')).toBe(1010);
    expect(await written(out, 0, 'B20000')).toBe(90_995);
  });

  it('a table’s amount column and totals row, through its structured references', async () => {
    // B6 (item 5's quantity, 6) becomes 50: its amount 125, the total 4,500 less 15 plus 125
    const out = await edited('table', 1000);
    expect(out.notRecalculated ?? []).toEqual([]);
    expect(await written(out, 0, 'D6')).toBe(125);
    const before = await parseXlsx(RECALC_SHAPES.table.build('base', 1000));
    const total = Object.values(before.sheets[0].cells).find(
      (cell) => toA1(cell.r, cell.c) === 'D1002',
    );
    expect(await written(out, 0, 'D1002')).toBe(Number(total?.value) - 15 + 125);
  });
});

describe('each shape stops where limitations.md says', () => {
  // at its edge an edit (two evaluations) or a merge (four) recalculates; one step past it, not
  it.each(
    Object.entries(RECALC_SHAPES).flatMap(([name, shape]) =>
      (['edit', 'merge'] as const).map((op) => [name, op, shape.edge[op]] as const),
    ),
  )(
    '%s, %s: %j',
    async (name, op, edge) => {
      const shape = RECALC_SHAPES[name];
      const evaluations = op === 'edit' ? 2 : 4;
      const at = await parseXlsx(shape.build('base', edge.size));
      expect(recalcNotice(at, evaluations)).toBeNull();
      if (op === 'merge') checkMergeBudget([at, at, at], DEFAULT_LIMITS);
      if (edge.next === undefined) return;
      const past = shape.build('base', edge.next);
      if (edge.stoppedBy === 'cells') {
        await expect(parseXlsx(past)).rejects.toThrow(/cells/);
        return;
      }
      const model = await parseXlsx(past);
      if (edge.stoppedBy === 'budget')
        expect(recalcNotice(model, evaluations)).toBe(RECALC_SKIPPED);
      else
        expect(() => checkMergeBudget([model, model, model], DEFAULT_LIMITS)).toThrow(
          MergeBudgetError,
        );
    },
    120_000,
  );
});

describe('a merge has the budget shared out by the times it evaluates the workbook', () => {
  it('a SUMIFS summary an edit recalculates and a merge does not', async () => {
    const n = Math.round(
      (RECALC_SHAPES.sumifs.edge.edit.size + RECALC_SHAPES.sumifs.edge.merge.size) / 2,
    );
    const shape = RECALC_SHAPES.sumifs;
    const files = (['base', 'main', 'draft'] as const).map((side) => shape.build(side, n));
    const models = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
    expect(recalcNotice(models[0])).toBeNull();
    const result = xlsxEngine.merge(models[0], models[1], models[2], {});
    expect(result.notices).toContain(RECALC_SKIPPED);
  }, 120_000);
});

describe('a table’s structured references, written as the cells they read', () => {
  const table: TableRange = {
    name: 'Sales',
    sheet: 'Data sheet',
    r1: 1,
    c1: 1,
    r2: 12,
    c2: 4,
    columns: ['Item', 'Qty', 'Price', 'Amount'],
    headerRows: 1,
    totalsRows: 1,
  };
  const tables = new Map([['sales', table]]);
  it.each([
    ['SUM(Sales[Amount])', { r: 20, c: 1 }, "SUM('Data sheet'!$D$2:$D$11)"],
    [
      'sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]',
      { r: 5, c: 4 },
      "'Data sheet'!$B$5*'Data sheet'!$C$5",
    ],
    ['SUM(Sales[[Qty]:[Price]])', { r: 20, c: 1 }, "SUM('Data sheet'!$B$2:$C$11)"],
    ['Sales[[#Totals],[Amount]]', { r: 20, c: 1 }, "'Data sheet'!$D$12"],
    ['COUNTA(Sales[#All])', { r: 20, c: 1 }, "COUNTA('Data sheet'!$A$1:$D$12)"],
    ['SUM(Sales[[#Headers],[#Data],[Qty]])', { r: 20, c: 1 }, "SUM('Data sheet'!$B$1:$B$11)"],
    // left as they are, and not computed: two columns apart, #This Row outside the data, no such column
    ['SUM(Sales[[Qty],[Amount]])', { r: 20, c: 1 }, 'SUM(Sales[[Qty],[Amount]])'],
    ['Sales[[#This Row],[Qty]]', { r: 20, c: 1 }, 'Sales[[#This Row],[Qty]]'],
    ['SUM(Sales[Cost])', { r: 20, c: 1 }, 'SUM(Sales[Cost])'],
    // text, a quoted sheet's name and another workbook are not tables
    [
      '"Sales[Amount]"&Sales[[#This Row],[Item]]',
      { r: 3, c: 5 },
      '"Sales[Amount]"&\'Data sheet\'!$A$3',
    ],
    ["'Sales[x]'!A1+[1]Sales!A1", { r: 3, c: 5 }, "'Sales[x]'!A1+[1]Sales!A1"],
    ['Other[Amount]+NotSales[Qty]', { r: 3, c: 5 }, 'Other[Amount]+NotSales[Qty]'],
  ])('%s', (formula, at, expected) => {
    expect(withTablesWritten(formula, tables, at)).toBe(expected);
  });
});
