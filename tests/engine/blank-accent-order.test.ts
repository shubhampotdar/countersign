/**
 * The twenty-second review's must 1, shoulds 2 and 3 and minor 3, in the
 * engine as configured (recalc.ts config, excel-rounding.ts patches):
 * - "" from a formula is blank to COUNTBLANK and to the criterion "", as in
 *   Excel; "<>" counts it, as Excel does (it is not an empty cell).
 * - text compares whatever its case but not whatever its accents, in
 *   comparisons, exact and sorted lookups, and criteria.
 * - a sorted lookup over text of mixed case finds Excel's row.
 * - a text-order criterion ("<c") compares text in that order.
 */
import { HyperFormula } from 'hyperformula';
import { afterEach, describe, expect, it } from 'vitest';
import { applyEditsDetailed } from '../../src/engine';
import { config } from '../../src/engine/xlsx/recalc';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

const engines: HyperFormula[] = [];
afterEach(() => {
  for (const hf of engines.splice(0)) hf.destroy();
});

/** The value of `formula` over one sheet holding `grid` (formulas go in column H). */
function value(grid: unknown[][], formula: string): unknown {
  const rows = grid.map((row) => [...row]);
  rows[0] ??= [];
  rows[0][7] = formula;
  const hf = HyperFormula.buildFromArray(rows as never, config(false));
  engines.push(hf);
  const got = hf.getCellValue({ sheet: 0, row: 0, col: 7 });
  return typeof got === 'object' && got !== null && 'type' in got ? `#${String(got.type)}` : got;
}

/** B1:B4 = 2, "" from a formula, nothing, 8; C1:C4 = 1, 3, 5, 7. */
const blanks = [
  [1, '=A1*2', 1],
  [0, '=IF(A2>0,A2*2,"")', 3],
  [null, null, 5],
  [4, '=A4*2', 7],
];

describe('a formula that gives "" is blank, as in Excel', () => {
  it.each([
    ['COUNTBLANK(B1:B4)', 2],
    ['COUNTIF(B1:B4,"")', 2],
    ['SUMIF(B1:B4,"",C1:C4)', 8],
    ['COUNTIFS(B1:B4,"",C1:C4,">2")', 2],
    ['AVERAGEIF(B1:B4,"",C1:C4)', 4],
    // "<>" is every cell that is not empty: "" from a formula is counted, as Excel counts it
    ['COUNTIF(B1:B4,"<>")', 3],
    ['SUMIF(B1:B4,"<>",C1:C4)', 11],
  ])('%s is %s', (formula, expected) => {
    expect(value(blanks, `=${formula}`)).toBe(expected);
  });

  it('an edit that leaves a cell "" writes Excel\'s counts, unmarked', async () => {
    const book = buildZip(
      oneSheet(
        '<sheetData>' +
          '<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>IF(A1&gt;0,A1*2,"")</f><v>4</v></c><c r="C1"><v>1</v></c></row>' +
          '<row r="2"><c r="A2"><v>3</v></c><c r="B2"><f>IF(A2&gt;0,A2*2,"")</f><v>6</v></c><c r="C2"><v>3</v></c></row>' +
          '<row r="3"><c r="A3"><f>COUNTBLANK(B1:B2)</f><v>0</v></c><c r="B3"><f>SUMIF(B1:B2,"",C1:C2)</f><v>0</v></c></row>' +
          '</sheetData>',
      ),
    );
    const out = await applyEditsDetailed(book, [
      { kind: 'set', sheet: 'S1', addr: 'A2', input: '0' },
    ]);
    expect(out.notRecalculated ?? []).toEqual([]);
    const cells = (await parseXlsx(out.buffer)).sheets[0].cells;
    expect(cells['3:1']?.value).toBe(1);
    expect(cells['3:2']?.value).toBe(3);
  });
});

describe('text compares whatever its case, not whatever its accents', () => {
  const names = [
    ['Maria', 100],
    ['José', 200],
    ['Zoë', 300],
    ['APPLE', 400],
  ];
  it.each([
    ['"Jose"="José"', false],
    ['"apple"="APPLE"', true],
    ['IFERROR(VLOOKUP("Jose",A1:B4,2,0),"none")', 'none'],
    ['VLOOKUP("josé",A1:B4,2,0)', 200],
    ['IFERROR(MATCH("Zoe",A1:A4,0),"none")', 'none'],
    ['MATCH("apple",A1:A4,0)', 4],
    ['COUNTIF(A1:A4,"Jose")', 0],
    ['COUNTIF(A1:A4,"JOSÉ")', 1],
    ['XLOOKUP("maria",A1:A4,B1:B4)', 100],
  ])('%s is %s', (formula, expected) => {
    expect(value(names, `=${formula}`)).toBe(expected);
  });
});

describe("a sorted lookup over text of mixed case finds Excel's row", () => {
  // in Excel's order, case aside: Apple < banana < Cherry; "c" falls between banana and Cherry
  const tiers = [
    ['Apple', 'A'],
    ['banana', 'B'],
    ['Cherry', 'C'],
    ['date', 'D'],
  ];
  it.each([
    ['VLOOKUP("c",A1:B4,2,1)', 'B'],
    ['MATCH("c",A1:A4,1)', 2],
    ['MATCH("CHERRY",A1:A4,1)', 3],
    ['VLOOKUP("Dog",A1:B4,2)', 'D'],
    ['IFERROR(MATCH("aa",A1:A4,1),"none")', 'none'],
    ['XLOOKUP("c",A1:A4,B1:B4,"none",1)', 'C'],
    ['XLOOKUP("c",A1:A4,B1:B4,"none",-1)', 'B'],
  ])('%s is %s', (formula, expected) => {
    expect(value(tiers, `=${formula}`)).toBe(expected);
  });

  it('descending (MATCH -1): the smallest value at or above the key', () => {
    const down = [['date'], ['Cherry'], ['banana'], ['Apple']];
    expect(value(down, '=MATCH("c",A1:A4,-1)')).toBe(2);
    expect(value(down, '=MATCH("BANANA",A1:A4,-1)')).toBe(3);
  });

  it('a long sorted line (indexed) gives what a short one does, and follows an edit', () => {
    const rows = Array.from({ length: 60 }, (_, k) => [
      k % 2 ? `Item${String(k).padStart(3, '0')}` : `item${String(k).padStart(3, '0')}`,
      k,
    ]);
    rows[0][7] = '=VLOOKUP("ITEM030x",A1:B60,2,1)';
    const hf = HyperFormula.buildFromArray(rows as never, config(false));
    engines.push(hf);
    expect(hf.getCellValue({ sheet: 0, row: 0, col: 7 })).toBe(30);
    hf.setCellContents({ sheet: 0, row: 31, col: 0 }, [['item030y']]);
    hf.setCellContents({ sheet: 0, row: 31, col: 1 }, [[999]]);
    expect(hf.getCellValue({ sheet: 0, row: 0, col: 7 })).toBe(30);
    hf.setCellContents({ sheet: 0, row: 31, col: 0 }, [['ITEM030w']]);
    expect(hf.getCellValue({ sheet: 0, row: 0, col: 7 })).toBe(999);
  });
});

describe('a text-order criterion compares text, case aside', () => {
  const words = [
    ['apple', 1],
    ['Banana', 2],
    ['cherry', 4],
    [5, 8],
    ['Date', 16],
    [true, 32],
  ];
  it.each([
    ['COUNTIF(A1:A6,"<c")', 2],
    ['COUNTIF(A1:A6,"<=Cherry")', 3],
    ['COUNTIF(A1:A6,">b")', 3],
    ['SUMIF(A1:A6,">=C",B1:B6)', 20],
    ['MAXIFS(B1:B6,A1:A6,"<D")', 4],
    ['COUNTIFS(A1:A6,">a",A1:A6,"<d")', 3],
  ])('%s is %s', (formula, expected) => {
    expect(value(words, `=${formula}`)).toBe(expected);
  });
});

describe('AND, OR and XOR leave out text a returned reference reads, as Excel does (minor 2)', () => {
  // A1 1, A2 the text "abc", A3 0
  const cells = [[1], ['abc'], [0]];
  it.each([
    ['AND(1,INDEX(A1:A3,2))', true],
    ['IFERROR(AND(INDEX(A1:A3,2)),"none")', 'none'],
    ['OR(0,IF(A1=1,A2,A3))', false],
    ['AND(1,(A2))', true],
    ['OR(0,IFERROR(A2,A3))', false],
    ['AND(1,CHOOSE(2,A1,A2))', true],
    ['XOR(1,OFFSET(A1,1,0))', true],
    // a branch that is a value, not a reference: the text is read, and is no logical
    ['IFERROR(AND(1,IF(A1=1,A2,"x")),"#VALUE!")', '#VALUE!'],
  ])('%s is %s', (formula, expected) => {
    expect(value(cells, `=${formula}`)).toBe(expected);
  });
});
