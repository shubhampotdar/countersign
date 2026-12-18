/**
 * Exact lookups in a range in no order (excel-rounding.ts exactLookupsByCase):
 * text matches whatever its case and never with other accents, as in Excel;
 * and a range read once into an index gives what a search value by value
 * gives after any change: a value typed, a row inserted or removed, a value a
 * formula computes anew. CERS3_Workbook's edit took 35 s, most of it
 * normalizing the same ranges on every lookup; it takes 12 now.
 */
import { HyperFormula } from 'hyperformula';
import { afterEach, describe, expect, it } from 'vitest';
import { config } from '../../src/engine/xlsx/recalc';

const engines: HyperFormula[] = [];
afterEach(() => {
  for (const hf of engines.splice(0)) hf.destroy();
});

/** An engine over one sheet: `rows` in A and B, and `formulas` in D1, D2, … */
function engine(rows: Array<[unknown, unknown]>, formulas: string[]): HyperFormula {
  const grid: unknown[][] = rows.map(([a, b]) => [a, b]);
  for (const [k, formula] of formulas.entries()) {
    grid[k] ??= [null, null];
    grid[k][3] = formula;
  }
  const hf = HyperFormula.buildFromArray(grid as never, config(false));
  engines.push(hf);
  return hf;
}

const at = (hf: HyperFormula, row: number) => hf.getCellValue({ sheet: 0, row, col: 3 });

/** `count` rows of names and numbers, with `extra` at the end: long enough to be indexed. */
const names = (count: number, extra: Array<[unknown, unknown]> = []): Array<[unknown, unknown]> => [
  ...Array.from({ length: count }, (_, k): [unknown, unknown] => [`name${k}`, k]),
  ...extra,
];

describe('an exact lookup in a range in no order', () => {
  it.each([
    ['short', 5],
    ['indexed', 100],
  ])('%s: case is ignored, accents are not', (_what, count) => {
    const rows = names(count, [
      ['résumé', 1001],
      ['Apple', 1002],
    ]);
    const hf = engine(rows, [
      `=VLOOKUP("résumé",A1:B${rows.length},2,0)`,
      `=IFERROR(VLOOKUP("resume",A1:B${rows.length},2,0),"none")`,
      `=MATCH("APPLE",A1:A${rows.length},0)`,
      `=XLOOKUP("apple",A1:A${rows.length},B1:B${rows.length})`,
    ]);
    expect(at(hf, 0)).toBe(1001);
    expect(at(hf, 1)).toBe('none');
    expect(at(hf, 2)).toBe(rows.length);
    expect(at(hf, 3)).toBe(1002);
  });

  it('the first match, and the last where asked for (XLOOKUP from the end)', () => {
    const rows = names(60, [
      ['twice', 1],
      ['TWICE', 2],
    ]);
    const hf = engine(rows, [
      `=MATCH("twice",A1:A${rows.length},0)`,
      `=XLOOKUP("twice",A1:A${rows.length},B1:B${rows.length},"none",0,-1)`,
    ]);
    expect(at(hf, 0)).toBe(61);
    expect(at(hf, 1)).toBe(2);
  });

  it('follows a value typed into the range', () => {
    const hf = engine(names(80), ['=MATCH("found",A1:A80,0)']);
    expect((at(hf, 0) as { type?: string }).type).toBe('NA');
    hf.setCellContents({ sheet: 0, row: 40, col: 0 }, [['found']]);
    expect(at(hf, 0)).toBe(41);
    hf.setCellContents({ sheet: 0, row: 40, col: 0 }, [['gone']]);
    expect((at(hf, 0) as { type?: string }).type).toBe('NA');
  });

  it('follows rows inserted and removed above the match', () => {
    const hf = engine(names(80), ['=MATCH("name50",A1:A80,0)']);
    expect(at(hf, 0)).toBe(51);
    hf.addRows(0, [10, 2]);
    expect(hf.getCellFormula({ sheet: 0, row: 0, col: 3 })).toBe('=MATCH("name50",A1:A82,0)');
    expect(at(hf, 0)).toBe(53);
    hf.removeRows(0, [5, 4]);
    expect(at(hf, 0)).toBe(49);
  });

  it('follows a value a formula in the range computes anew', () => {
    const rows = names(70);
    rows[30] = ['=B70&"x"', 0];
    const hf = engine(rows, ['=MATCH("69x",A1:A70,0)', '=MATCH("5x",A1:A70,0)']);
    expect(at(hf, 0)).toBe(31);
    hf.setCellContents({ sheet: 0, row: 69, col: 1 }, [[5]]);
    expect((at(hf, 0) as { type?: string }).type).toBe('NA');
    expect(at(hf, 1)).toBe(31);
  });
});
