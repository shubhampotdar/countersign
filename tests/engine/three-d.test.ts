/**
 * 3-D references, quoted or not (the tenth review, must 3; three-d.ts): one
 * recognition in the reading; computed exactly where they are whole
 * arguments of a list function, written out over their sheets in the
 * workbook's order; marked anywhere else; never the #REF! HyperFormula gives
 * for a name it reads as one sheet. Sheets S, Jan, Feb, Mar 24, O'Brien,
 * Q1 '24 hold A1 = 0, 1, 2, 3, 4, 5.
 */
import { describe, expect, it } from 'vitest';
import { AxisMap, transformFormula } from '../../src/engine/xlsx/formula';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { expandedThreeD, threeDReferences } from '../../src/engine/xlsx/three-d';
import { cellKey, type CellModel, type Workbook } from '../../src/engine/xlsx/types';
import { recalcModel } from '../../src/engine/xlsx/recalc';

const NAMES = ['S', 'Jan', 'Feb', 'Mar 24', "O'Brien", "Q1 '24"];

/** The book, its sheets in `order`, with S!D1 holding `formula` and Excel's `stored` value. */
function book(formula: string, stored: number, order = NAMES, jan = 1): Workbook {
  return {
    sheets: order.map((name) => {
      const cells: Record<string, CellModel> = {
        [cellKey(1, 1)]: { r: 1, c: 1, value: name === 'Jan' ? jan : NAMES.indexOf(name) },
      };
      if (name === 'S') cells[cellKey(1, 4)] = { r: 1, c: 4, formula, value: stored };
      return { name, rowCount: 2, colCount: 4, cells };
    }),
    date1904: false,
    precisionAsDisplayed: false,
    tables: [],
  };
}

const D1 = { sheet: 'S', r: 1, c: 4 };
/** every sheet's A1, Jan's changed: what any 3-D reference here reads */
const EVERY_A1 = NAMES.map((sheet) => ({ sheet, r: 1, c: 1 }));

/** S!D1 recalculated with Jan!A1 at 10, every A1 changed: its value, or 'marked'. */
function withJanAt10(formula: string, order = NAMES): unknown {
  const model = book(formula, 0, order, 10);
  const out = recalcModel(model, { changed: EVERY_A1 });
  const cell = out.model.sheets.find((sheet) => sheet.name === 'S')?.cells[cellKey(1, 4)];
  return cell?.stale ? 'marked' : cell?.value;
}

describe('a 3-D reference, quoted or not', () => {
  it.each([
    ['SUM(Jan:Feb!A1)', 12],
    ["SUM('Jan:Mar 24'!A1)", 15],
    ["SUM('Feb:O''Brien'!A1)", 9],
    ["SUM('Jan:Q1 ''24'!A1)", 24],
    ["SUM('O''Brien:Q1 ''24'!A1)", 9],
    ["SUM('Mar 24:Jan'!A1)", 15],
    ["COUNT('Jan:Q1 ''24'!A1)", 5],
    ["AVERAGE('Jan:Feb'!A1)", 6],
    ["MAX('Jan:Mar 24'!A1,1)", 10],
    ['SUM(Jan:Feb!A1:A2)', 12],
    ["SUM('Jan:Feb'!A1)+SUM(Feb:Feb!A1)", 14],
  ])('%s is computed as Excel does: %d', (formula, want) => {
    expect(withJanAt10(formula)).toBe(want);
  });

  it('a sheet moved between the two named is counted, as Excel counts it', () => {
    // Q1 '24 moved between Jan and Feb
    const order = ['S', 'Jan', "Q1 '24", 'Feb', 'Mar 24', "O'Brien"];
    expect(withJanAt10('SUM(Jan:Feb!A1)', order)).toBe(17);
  });

  it.each([
    ["IFERROR(SUM('Jan:Mar 24'!A1),0)", 15],
    ["SUM('Jan:Mar 24'!A1)+1", 16],
  ])('%s: the list function computed, then what holds it', (formula, want) => {
    expect(withJanAt10(formula)).toBe(want);
  });

  it.each([
    "'Jan:Mar 24'!A1*2",
    "INDEX('Jan:Mar 24'!A1,1)",
    'SUMIF(\'Jan:Mar 24\'!A1,">0")',
    "SUM('Jan:Nowhere'!A1)",
  ])('%s, where it cannot be written out exactly, is marked', (formula) => {
    expect(withJanAt10(formula)).toBe('marked');
  });

  it('is found once, quoted or not, outside strings', () => {
    expect(
      threeDReferences(`SUM(Jan:Feb!A1,'Mar 24:Q1 ''24'!B2:C3)&"Jan:Feb!A1"&'O''Brien'!A1`).map(
        (found) => [found.first, found.last, found.ref],
      ),
    ).toEqual([
      ['Jan', 'Feb', 'A1'],
      ['Mar 24', "Q1 '24", 'B2:C3'],
    ]);
  });

  it('is written out with each sheet quoted as Excel quotes it', () => {
    expect(expandedThreeD("SUM('Feb:O''Brien'!A1)", NAMES)).toBe(
      "SUM(Feb!A1,'Mar 24'!A1,'O''Brien'!A1)",
    );
    expect(expandedThreeD("SUM('Jan:Mar 24'!A1)*2", NAMES)).toBe(
      "SUM(Jan!A1,Feb!A1,'Mar 24'!A1)*2",
    );
    expect(expandedThreeD("'Jan:Mar 24'!A1*2", NAMES)).toBeUndefined();
  });

  it('through a merge, the draft’s stored value is computed again, not made #REF!', () => {
    // Main sets Jan!A1 = 10; the draft types the same formula into S!D2 (the review's p/t13)
    const formula = "SUM('Jan:Mar 24'!A1)";
    const base = book(formula, 6);
    const main = book(formula, 15, NAMES, 10);
    const draft = book(formula, 6);
    draft.sheets[0].cells[cellKey(2, 4)] = { r: 2, c: 4, formula, value: 6 };
    const cells = mergeWorkbooks(base, main, draft).model.sheets[0].cells;
    expect([cells[cellKey(1, 4)]?.value, cells[cellKey(2, 4)]?.value]).toEqual([15, 15]);
    expect([cells[cellKey(1, 4)]?.stale, cells[cellKey(2, 4)]?.stale]).toEqual([
      undefined,
      undefined,
    ]);
  });
});

describe('an error from the engine not reading a formula is never Excel’s', () => {
  it.each([
    ['a function given no argument', 'ISBLANK()'],
    ['a sheet the engine reads as missing', "SUM('Jan:Mar 24'!A1)*SUM('Nowhere'!A1)"],
  ])('%s is marked', (_, formula) => {
    const out = recalcModel(book(formula, 0), { changed: [D1] });
    expect(out.stale).toEqual([D1]);
  });
});

describe('a 3-D reference when rows move or sheets are renamed', () => {
  // found by written-values.test.ts once 3-D references were computed: SUM(S1:S2!A1) was read as
  // the range S1:S2 and A1, and a row deleted on S1 made it SUM(S1:S1!A1)
  const rowOneDeleted = new AxisMap([0, 0], -1);
  const lookup = (renamed: Record<string, string | null>) => (name: string) =>
    name in renamed
      ? {
          newName: renamed[name],
          rows: name === 'S1' ? rowOneDeleted : AxisMap.identity(),
          cols: AxisMap.identity(),
        }
      : undefined;

  it.each([
    ['SUM(S1:S2!A1)', { S1: 'S1' }, 'SUM(S1:S2!A1)'],
    ["SUM('S1:S2'!A1:B3)", { S1: 'S1' }, "SUM('S1:S2'!A1:B3)"],
    ['SUM(S1:S2!A1)', { S1: 'S1', S2: 'Two' }, "SUM('S1:Two'!A1)"],
    ['SUM(S1:S2!A1)', { S1: 'S1', S2: null }, 'SUM(#REF!)'],
    ['SUM(S1:S2!A1)+S1!A3', { S1: 'S1' }, "SUM(S1:S2!A1)+'S1'!A2"],
  ])('%s, %j: %s', (formula, renamed, want) => {
    expect(transformFormula(formula, 'S1', lookup(renamed))).toBe(want);
  });
});
