/**
 * SUBTOTAL and AGGREGATE skip the cells of their ranges that hold a subtotal
 * (the tenth review, must 2), and calibration holds for every input file of a
 * merge. Each value below is Excel's, worked by hand: a grand total over group
 * subtotals counts each number once.
 *
 * The third case of the review (a merge where Main changed nothing overwrote
 * the draft's stored 6 with 12) broke the rule that a value Excel stored is
 * replaced only by one the engine reproduces from the same inputs: the merge
 * calibrated against Main's file alone, where the grand total over a typed 6
 * is 12 and the engine agreed; the draft's file, where Excel stored 6 over a
 * subtotal, was never compared. Now each input file is.
 */
import { describe, expect, it } from 'vitest';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { skippingNestedSubtotals } from '../../src/engine/xlsx/nested-subtotals';
import { cellKey, type CellModel, type Workbook } from '../../src/engine/xlsx/types';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { worksheet, workbookParts } from './builders/packages';
import { buildZip } from './builders/zip';

type Spec = Record<string, number | [string, number]>;

/** A one-sheet workbook model (its sheet S1): each address a number, or a formula and the value Excel stored. */
function model(spec: Spec): Workbook {
  const cells: Record<string, CellModel> = {};
  for (const [addr, held] of Object.entries(spec)) {
    const r = Number(addr.slice(1));
    const c = addr.charCodeAt(0) - 64;
    cells[cellKey(r, c)] = Array.isArray(held)
      ? { r, c, formula: held[0], value: held[1] }
      : { r, c, value: held };
  }
  return {
    sheets: [{ name: 'S1', rowCount: 9, colCount: 4, cells }],
    date1904: false,
    precisionAsDisplayed: false,
    tables: [],
  };
}

/** The same workbook as a file. */
function file(spec: Spec): Buffer {
  const rows = new Map<number, string[]>();
  for (const [addr, held] of Object.entries(spec)) {
    const r = Number(addr.slice(1));
    const xml = Array.isArray(held)
      ? `<c r="${addr}"><f>${held[0]}</f><v>${held[1]}</v></c>`
      : `<c r="${addr}"><v>${held}</v></c>`;
    rows.set(r, [...(rows.get(r) ?? []), xml]);
  }
  const data = [...rows.entries()]
    .toSorted((a, b) => a[0] - b[0])
    .map(([r, cells]) => `<row r="${r}">${cells.join('')}</row>`)
    .join('');
  return Buffer.from(buildZip(workbookParts([worksheet(`<sheetData>${data}</sheetData>`)])));
}

/** Each address's value after the edits, or 'marked' where it keeps Excel's, marked. */
async function edited(spec: Spec, addr: string, input: string, look: string[]) {
  const out = await applyEditsDetailed(file(spec), [{ kind: 'set', sheet: 'S1', addr, input }]);
  const marked = new Set(out.notRecalculated ?? []);
  const sheet = (await parseXlsx(out.buffer)).sheets[0];
  return look.map((at) => {
    if (marked.has(`'S1'!${at}`)) return 'marked';
    return sheet.cells[cellKey(Number(at.slice(1)), at.charCodeAt(0) - 64)]?.value;
  });
}

/** Each address's value in the merged model, or 'marked'. */
function merged(base: Spec, main: Spec, draft: Spec, look: string[]) {
  const result = mergeWorkbooks(model(base), model(main), model(draft));
  const cells = result.model.sheets[0].cells;
  return look.map((at) => {
    const cell = cells[cellKey(Number(at.slice(1)), at.charCodeAt(0) - 64)];
    return cell?.stale ? 'marked' : cell?.value;
  });
}

const TOP: Spec = { B1: 1, B2: 2, B3: 3 };

describe('a subtotal over a subtotal counts each number once', () => {
  it('a typed 6 turned into the subtotal of the rows above: the grand total is 6 (edit)', async () => {
    const book = { ...TOP, B4: 6, B5: ['SUBTOTAL(9,B1:B4)', 12] } satisfies Spec;
    expect(await edited(book, 'B4', '=SUBTOTAL(9,B1:B3)', ['B4', 'B5'])).toEqual([6, 6]);
  });

  it('the subtotal turned into a typed 6: the grand total is 12 (edit)', async () => {
    const book = {
      ...TOP,
      B4: ['SUBTOTAL(9,B1:B3)', 6],
      B5: ['SUBTOTAL(9,B1:B4)', 6],
    } satisfies Spec;
    expect(await edited(book, 'B4', '6', ['B4', 'B5'])).toEqual([6, 12]);
  });

  it('a number above changed: both totals move by it, the nested one counted once (edit)', async () => {
    const book = {
      ...TOP,
      B4: ['SUBTOTAL(9,B1:B3)', 6],
      B5: ['SUBTOTAL(9,B1:B4)', 6],
    } satisfies Spec;
    expect(await edited(book, 'B1', '5', ['B4', 'B5'])).toEqual([10, 10]);
  });

  it('sections with their subtotals and a grand total over them all (edit)', async () => {
    const book = {
      ...TOP,
      B4: ['SUBTOTAL(9,B1:B3)', 6],
      B5: 5,
      B6: 5,
      B7: 1,
      B8: ['SUBTOTAL(9,B5:B7)', 11],
      B9: ['SUBTOTAL(9,B1:B8)', 17],
    } satisfies Spec;
    // 50 + 5 + 1 = 56; 1 + 2 + 3 + 50 + 5 + 1 = 62 (the review's label said 61 and 67: its sums
    // took B6 as 10)
    expect(await edited(book, 'B5', '50', ['B8', 'B9'])).toEqual([56, 62]);
  });

  it('AGGREGATE with option 0 skips the subtotal, or is marked (the engine has no AGGREGATE)', async () => {
    const book = { ...TOP, B4: 6, B5: ['AGGREGATE(9,0,B1:B4)', 12] } satisfies Spec;
    const [, total] = await edited(book, 'B4', '=SUBTOTAL(9,B1:B3)', ['B4', 'B5']);
    expect([6, 'marked']).toContain(total);
  });

  it('the draft turned B4 into the subtotal and Main changed nothing it reads: the draft’s 6 stands (merge)', () => {
    const base = { ...TOP, B4: 6, B5: ['SUBTOTAL(9,B1:B4)', 12] } satisfies Spec;
    const main = { ...base, D9: 1 } satisfies Spec;
    const draft = {
      ...TOP,
      B4: ['SUBTOTAL(9,B1:B3)', 6],
      B5: ['SUBTOTAL(9,B1:B4)', 6],
    } satisfies Spec;
    expect(merged(base, main, draft, ['B4', 'B5'])).toEqual([6, 6]);
  });

  it('Main changed B1 to 10 and the draft turned B4 into the subtotal: 15 and 15 (merge)', () => {
    const base = { ...TOP, B4: 6, B5: ['SUBTOTAL(9,B1:B4)', 12] } satisfies Spec;
    const main = { ...base, B1: 10, B5: ['SUBTOTAL(9,B1:B4)', 21] } satisfies Spec;
    const draft = {
      ...TOP,
      B4: ['SUBTOTAL(9,B1:B3)', 6],
      B5: ['SUBTOTAL(9,B1:B4)', 6],
    } satisfies Spec;
    expect(merged(base, main, draft, ['B4', 'B5'])).toEqual([15, 15]);
  });
});

/** What the engine is given at an address in place of the formula there. */
const formulaAt = (spec: Spec, addr: string): string | undefined =>
  skippingNestedSubtotals(model(spec)).model.sheets[0].cells[
    cellKey(Number(addr.slice(1)), addr.charCodeAt(0) - 64)
  ]?.formula;

/** The formulas whose skipping cannot be written out, to be marked. */
const unclear = (spec: Spec): string[] => [...skippingNestedSubtotals(model(spec)).unclear];

describe('what the engine is given in place of a subtotal over a subtotal', () => {
  it.each([
    ['SUBTOTAL(9,B1:B4)', 'SUBTOTAL(9,B1:B3)'],
    ['SUBTOTAL(109,B1:B9)', 'SUBTOTAL(109,B1:B3,B5:B9)'],
    ['SUBTOTAL(9,A1:C9)', 'SUBTOTAL(9,A1:C3,A4,C4,A5:C9)'],
    ['SUBTOTAL(9,B:B)', 'SUBTOTAL(9,B1:B3,B5:B1048576)'],
    ['SUBTOTAL(9,S1!B1:B4)', 'SUBTOTAL(9,S1!B1:B3)'],
    ['SUBTOTAL(9,B1:B3)', 'SUBTOTAL(9,B1:B3)'],
    ['AGGREGATE(9,0,B1:B4)', 'AGGREGATE(9,0,B1:B3)'],
    ['AGGREGATE(9,3,B1:B4)', 'AGGREGATE(9,3,B1:B3)'],
    ['AGGREGATE(9,4,B1:B4)', 'AGGREGATE(9,4,B1:B4)'],
    ['SUM(B1:B4)+SUBTOTAL(9,B1:B4)', 'SUM(B1:B4)+SUBTOTAL(9,B1:B3)'],
  ])('D1 = %s is computed as %s', (formula, given) => {
    const spec = { ...TOP, B4: ['SUBTOTAL(9,B1:B3)', 6], D1: [formula, 0] } satisfies Spec;
    expect(formulaAt(spec, 'D1')).toBe(given);
    expect(unclear(spec)).toEqual([]);
  });

  it.each([
    ['a range of nothing but subtotals', 'SUBTOTAL(9,B4)'],
    ['AGGREGATE with its option computed', 'AGGREGATE(9,B1,B1:B4)'],
    ['the array form of AGGREGATE', 'AGGREGATE(14,0,B1:B4,1)'],
    ['a range given through OFFSET', 'SUBTOTAL(9,OFFSET(B1,0,0,4,1))'],
  ])('%s is marked', (_, formula) => {
    const spec = { ...TOP, B4: ['SUBTOTAL(9,B1:B3)', 6], D1: [formula, 0] } satisfies Spec;
    expect(unclear(spec)).toEqual(['s1|1|4']);
  });

  it('a SUBTOTAL reading an AGGREGATE (which it may or may not skip) is marked', () => {
    const spec = {
      ...TOP,
      B4: ['AGGREGATE(9,0,B1:B3)', 6],
      D1: ['SUBTOTAL(9,B1:B4)', 0],
    } satisfies Spec;
    expect(unclear(spec)).toEqual(['s1|1|4']);
  });
});

describe('calibration holds for every input file of a merge', () => {
  it('a value the draft’s file stored that the engine does not reproduce from its inputs is kept, marked', () => {
    // the draft changed B1, and its file holds 999 for =B1*2: Excel computed it so there (the engine says 6)
    const base = { B1: 1, B5: ['B1*2', 2] } satisfies Spec;
    const main = { ...base, D9: 1 } satisfies Spec;
    const draft = { B1: 3, B5: ['B1*2', 999] } satisfies Spec;
    expect(merged(base, main, draft, ['B5'])).toEqual(['marked']);
  });

  it('one the draft’s file stored that the engine reproduces is computed', () => {
    const base = { B1: 1, B5: ['B1*2', 2] } satisfies Spec;
    const main = { ...base, D9: 1 } satisfies Spec;
    const draft = { B1: 3, B5: ['B1*2', 6] } satisfies Spec;
    expect(merged(base, main, draft, ['B5'])).toEqual([6]);
  });

  it('so does one the base file stored', () => {
    const base = { B1: 1, B5: ['B1*2', 999] } satisfies Spec;
    const main = { B1: 1, B5: ['B1*2', 2], D9: 1 } satisfies Spec;
    const draft = { B1: 3, B5: ['B1*2', 6] } satisfies Spec;
    expect(merged(base, main, draft, ['B5'])).toEqual(['marked']);
  });
});
