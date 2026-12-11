/**
 * A range read by position (the tenth review, should 2 and minor 1).
 *
 * Minor 1: a function given a range reads it by position unless it is
 * declared order-free, and order-free is trusted only where this generated
 * test shows it. Every function of the table not already declared to read by
 * position is given, under sixteen argument shapes, sixteen sets of numbers
 * (dense, with ties, cash flows) to HyperFormula, then the same numbers with
 * their lines permuted, with an empty line inserted, and both. The functions
 * whose result never moved, of those it computes on some shape, are
 * ORDER_FREE_FUNCTIONS exactly: the test's output is the list.
 *
 * Should 2: a range written where one value is expected (T!$A$1:$A$10*1)
 * reads, in a formula saved before dynamic arrays, the cell in the formula's
 * own row: it reads by position, so a moved formula is fed, and computed only
 * if calibration shows HyperFormula agrees with Excel; else it is marked.
 */
import { HyperFormula } from 'hyperformula';
import { describe, expect, it } from 'vitest';
import {
  ORDER_FREE_FUNCTIONS,
  readsOf,
  TOLD_FUNCTIONS,
  VOLATILE_FUNCTIONS,
} from '../../src/engine/xlsx/excel-functions';
import { quoteSheetName, toA1 } from '../../src/engine/xlsx/a1';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { FormulaReader, readsAs } from '../../src/engine/xlsx/reads';
import { config } from '../../src/engine/xlsx/recalc';
import { applyEditsDetailed, type CellEdit } from '../../src/engine/xlsx/write';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

const ROWS = 8;
/** Argument shapes: R and S two one-column ranges over the same lines, RR both columns. */
const SHAPES = [
  'F(R)',
  'F(RR)',
  'F(R,S)',
  'F(R,0.5)',
  'F(R,2)',
  'F(R,3)',
  'F(0.1,R)',
  'F(3,R)',
  'F(R,">2")',
  'F(R,">2",S)',
  'F(S,R,">2")',
  'F(R,S,2,1)',
  'F(2,0,1,R)',
  'F(R,1,0.5)',
  'F(",",TRUE,R)',
  'F(R,S,0.5)',
];
const CANDIDATES = [...TOLD_FUNCTIONS].filter(
  (name) => !readsOf(name)?.has('position') && !VOLATILE_FUNCTIONS.has(name),
);

/** A xorshift generator: the same numbers on every run. */
function generator(seed: number): () => number {
  let state = seed;
  return () => {
    state ^= state << 13;
    state >>>= 0;
    state ^= state >>> 17;
    state ^= state << 5;
    state >>>= 0;
    return state / 2 ** 32;
  };
}

/** The values of every candidate under every shape, over `rows` of the data sheet. */
function evaluate(rows: Array<Array<number | null>>): unknown[][] {
  const n = rows.length;
  const range = (m: string) =>
    m === 'RR' ? `D!$A$1:$B$${n}` : m === 'R' ? `D!$A$1:$A$${n}` : `D!$B$1:$B$${n}`;
  const formulas = CANDIDATES.map((name) =>
    SHAPES.map((shape) => `=${name}${shape.slice(1).replace(/\bRR\b|\bR\b|\bS\b/g, range)}`),
  );
  const hf = HyperFormula.buildFromSheets({ D: rows, F: formulas }, config(false));
  const values = hf.getSheetValues(hf.getSheetId('F') ?? 1) as unknown[][];
  hf.destroy();
  return values;
}

const computed = (value: unknown): boolean =>
  (typeof value === 'number' && Number.isFinite(value)) ||
  typeof value === 'string' ||
  typeof value === 'boolean';
const close = (a: number, b: number): boolean => Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a));
const NUMBER_IN_TEXT = /-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?/g;
/** Equal: numbers to nine digits, text the same but for its numbers (a complex number summed in another order). */
function same(a: unknown, b: unknown): boolean {
  if (typeof a === 'number' && typeof b === 'number') return close(a, b);
  if (typeof a !== 'string' || typeof b !== 'string') return a === b;
  const [x, y] = [a.match(NUMBER_IN_TEXT) ?? [], b.match(NUMBER_IN_TEXT) ?? []];
  return (
    a.replace(NUMBER_IN_TEXT, '#') === b.replace(NUMBER_IN_TEXT, '#') &&
    x.length === y.length &&
    x.every((v, k) => close(Number(v), Number(y[k])))
  );
}

/** The functions shown order-free, and for each one shown to move, how. */
function orderFreeShown(): { shown: string[]; moved: Map<string, string> } {
  const random = generator(1011);
  const evaluated = new Set<string>();
  const moved = new Map<string, string>();
  for (let trial = 0; trial < 16; trial++) {
    const data = Array.from({ length: ROWS }, (_, row) =>
      trial % 4 === 3
        ? // cash flows: a payment, then incomes and costs
          [
            row === 0 ? -100 : Math.round(random() * 4000) / 100,
            Math.round(random() * 2000 - 1000) / 100,
          ]
        : [
            trial % 2 ? 1 + Math.floor(random() * 4) : Math.round(random() * 1000) / 100,
            trial % 3 ? 1 + Math.floor(random() * 4) : Math.round(random() * 1000) / 100,
          ],
    );
    const order = data.map((_, i) => i);
    const permuted = order.toSorted(() => random() - 0.5);
    const gap = 1 + Math.floor(random() * (ROWS - 1));
    const lines = (which: number[], empty: boolean) => {
      const rows: Array<Array<number | null>> = which.map((i) => data[i]);
      if (empty) rows.splice(gap, 0, [null, null]);
      return rows;
    };
    const base = evaluate(lines(order, false));
    const variants = [
      evaluate(lines(permuted, false)),
      evaluate(lines(order, true)),
      evaluate(lines(permuted, true)),
    ];
    CANDIDATES.forEach((name, i) =>
      SHAPES.forEach((shape, j) => {
        const value = base[i][j];
        if (!computed(value)) return;
        evaluated.add(name);
        for (const variant of variants)
          if (!same(value, variant[i][j]) && !moved.has(name))
            moved.set(name, `${shape}: ${String(value)} then ${String(variant[i][j])}`);
      }),
    );
  }
  return { shown: [...evaluated].filter((name) => !moved.has(name)).toSorted(), moved };
}

describe('minor 1: order-free is what a generated test shows', () => {
  const { shown, moved } = orderFreeShown();

  it('the declared list is exactly the functions shown order-free', () => {
    expect([...ORDER_FREE_FUNCTIONS].toSorted()).toEqual(shown);
  });

  it('and the ones shown to move include SERIESSUM, NPV, IRR and N, which read by position', () => {
    for (const name of ['SERIESSUM', 'NPV', 'IRR', 'MIRR', 'N', 'CONCATENATE'])
      expect(moved.has(name), name).toBe(true);
  });
});

const reader = new FormulaReader({
  sheets: [
    { name: 'S', rowCount: 9, colCount: 9, cells: {} },
    { name: 'T', rowCount: 10, colCount: 1, cells: {} },
  ],
  names: [],
  tables: [],
});
const position = (formula: string): boolean =>
  readsAs(reader.read('S', formula, { r: 5, c: 3 }), 'position');

describe('which readings are by position', () => {
  it.each([
    // a function not shown order-free, given a range
    ['SERIESSUM(2,0,1,A1:A3)', true],
    ['NPV(0.1,A1:A3)', true],
    ['IRR(A1:A3)', true],
    // shown order-free, or given no range
    ['SUM(A1:A3)', false],
    ['SUM(A1:A3)*2', false],
    ['ABS(SUM(A1:A3))', false],
    ['NPV(0.1,SUM(A1:A3))', false],
    ['NPV(0.1,A1,A2)', false],
    // a range where one value is expected: Excel reads it by the formula's own row (should 2)
    ['T!$A$1:$A$10*1', true],
    ['A1:A3', true],
    ['IF(A1:A3>1,1,0)', true],
    ['@A1:A3', true],
    ['A1*1', false],
  ])('%s: %s', (formula, expected) => {
    expect(position(formula)).toBe(expected);
  });
});

type Cell = [addr: string, value: number, formula?: string];

/** Sheets S1, S2, … of numbers and formulas with Excel's cached value. */
function book(...sheets: Cell[][]): Buffer {
  const xml = sheets.map((cells) => {
    const rows = new Map<number, string[]>();
    for (const [addr, value, formula] of cells) {
      const r = Number(/\d+/.exec(addr)?.[0]);
      rows.set(r, [
        ...(rows.get(r) ?? []),
        `<c r="${addr}">${formula ? `<f>${formula.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')}</f>` : ''}<v>${value}</v></c>`,
      ]);
    }
    const body = [...rows]
      .toSorted(([a], [b]) => a - b)
      .map(([r, cellsXml]) => `<row r="${r}">${cellsXml.join('')}</row>`)
      .join('');
    return worksheet(`<sheetData>${body}</sheetData>`);
  });
  return buildZip(workbookParts(xml));
}

/** A cell of the written file: its value, or "marked" when it keeps Excel's value and is named. */
async function after(file: Buffer, edits: CellEdit[], at: string): Promise<unknown> {
  const out = await applyEditsDetailed(file, edits);
  const [sheet, addr] = at.split('!');
  if (out.notRecalculated?.includes(`${quoteSheetName(sheet)}!${addr}`)) return 'marked';
  const model = await parseXlsx(out.buffer);
  const found = Object.values(model.sheets.find((one) => one.name === sheet)?.cells ?? {}).find(
    (cell) => toA1(cell.r, cell.c) === addr,
  );
  return found?.value;
}

describe('a formula reading by position, moved, is fed and computed or marked, never stale', () => {
  it('SERIESSUM over coefficients with an empty line inserted (the review’s case 2): marked, not 7', async () => {
    const file = book([
      ['A1', 1],
      ['A2', 1],
      ['A3', 1],
      ['D1', 7, 'SERIESSUM(2,0,1,A1:A3)'],
    ]);
    // HyperFormula skips the empty coefficient (7) where Excel counts it where it stands
    expect(await after(file, [{ kind: 'insertRow', sheet: 'S1', row: 2 }], 'S1!D1')).toBe('marked');
  });

  it('NPV over cash flows moved whole, none empty: computed, the same', async () => {
    const file = book([
      ['A2', -100],
      ['A3', 60],
      ['A4', 70],
      ['D1', 11.269722013523669, 'NPV(0.1,A2:A4)'],
    ]);
    const value = await after(file, [{ kind: 'insertRow', sheet: 'S1', row: 1 }], 'S1!D2');
    expect(value).toBeCloseTo(-100 / 1.1 + 60 / 1.21 + 70 / 1.331, 9);
  });

  it('NPV with an empty line inserted among its cash flows: marked', async () => {
    const file = book([
      ['A2', -100],
      ['A3', 60],
      ['A4', 70],
      ['D1', 11.269722013523669, 'NPV(0.1,A2:A4)'],
    ]);
    expect(await after(file, [{ kind: 'insertRow', sheet: 'S1', row: 3 }], 'S1!D1')).toBe('marked');
  });

  it('a range where one value is expected, moved (the review’s case 3): not the old row’s 5, unmarked', async () => {
    const file = book(
      [['C5', 5, 'S2!$A$1:$A$10*1']],
      Array.from({ length: 10 }, (_, i): Cell => [`A${i + 1}`, i + 1]),
    );
    const value = await after(file, [{ kind: 'insertRow', sheet: 'S1', row: 2 }], 'S1!C6');
    // Excel: 6 (row 6 of S2). HyperFormula does not take the formula's row, calibration sees it
    expect([6, 'marked']).toContain(value);
  });
});
