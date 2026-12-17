/**
 * The calculation engine kept and updated between uses (kept-engine.ts, E3)
 * gives what a fresh one gives: over every real workbook and generated edits
 * on both sides of a merge, the merged values and the cells marked not
 * recalculated are those of the same merge with every engine built anew;
 * a formula whose function the dependency graph does not follow whole is
 * recomputed; an update writes only the rows that changed; and an engine a
 * use did not hand back healthy is not used again.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import * as fc from 'fast-check';
import { afterEach, describe, expect, it } from 'vitest';
import { isKind } from '../../src/engine/common/file-kinds';
import {
  dropKeptEngines,
  engineHolding,
  type EngineContent,
  engineUpdates,
  keeping,
  releaseEngine,
} from '../../src/engine/xlsx/kept-engine';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { config, recalcModel } from '../../src/engine/xlsx/recalc';
import { cellKey, complete, type Workbook, type WorkbookModel } from '../../src/engine/xlsx/types';
import { applyEdit, type Edit } from './builders/edits';

afterEach(() => {
  keeping.on = true;
  dropKeptEngines();
});

/** Each cell's value and whether it is marked, in a model. */
function valuesOf(model: WorkbookModel): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  for (const sheet of model.sheets)
    for (const [key, cell] of Object.entries(sheet.cells))
      out[`${sheet.name}!${key}`] = [cell.value ?? null, !!cell.stale];
  return out;
}

/** The merge, its notices and values, with engines kept (and warmed by a merge before), or each built anew. */
function merged(base: WorkbookModel, main: WorkbookModel, branch: WorkbookModel, kept: boolean) {
  keeping.on = kept;
  dropKeptEngines();
  if (kept) mergeWorkbooks(base, base, base);
  const result = mergeWorkbooks(base, main, branch);
  return { notices: result.notices ?? [], values: valuesOf(result.model) };
}

/** A typed value, a line inserted or deleted, or a name moved: the edits recalc-oracle generates. */
const edit = (sheets: number, rows: number, cols: number): fc.Arbitrary<Edit> =>
  fc.oneof(
    fc.record({
      kind: fc.constant('value' as const),
      sheet: fc.nat(sheets - 1),
      r: fc.integer({ min: 1, max: rows }),
      c: fc.integer({ min: 1, max: cols }),
      value: fc.integer({ min: -9, max: 99 }),
    }),
    fc.record({
      kind: fc.constantFrom('insert' as const, 'delete' as const),
      axis: fc.constantFrom('row' as const, 'col' as const),
      sheet: fc.nat(sheets - 1),
      at: fc.integer({ min: 1, max: Math.max(1, Math.min(rows, cols)) }),
    }),
    fc.record({ kind: fc.constant('name' as const), row: fc.integer({ min: 1, max: rows }) }),
  );

describe('a kept engine gives what a fresh one gives', () => {
  const dir = join(__dirname, '../fixtures/real/xlsx');
  it.each(readdirSync(dir).filter((name) => isKind(name, 'xlsx')))(
    'on the real workbook %s, a merge of an edit on each side',
    async (name) => {
      const base = await parseXlsx(readFileSync(join(dir, name)));
      const sheets = base.sheets.length;
      const rows = Math.min(Math.max(...base.sheets.map((sheet) => sheet.rowCount), 1), 60);
      const cols = Math.min(Math.max(...base.sheets.map((sheet) => sheet.colCount), 1), 12);
      // the same edits every run: a fixed seed per workbook
      const pairs = fc.sample(fc.tuple(edit(sheets, rows, cols), edit(sheets, rows, cols)), {
        numRuns: 3,
        seed: [...name].reduce((h, ch) => (h * 31 + ch.charCodeAt(0)) | 0, 7),
      });
      for (const [ours, theirs] of pairs) {
        const main = applyEdit(base, ours);
        const branch = applyEdit(base, theirs);
        const fresh = merged(base, main, branch, false);
        const kept = merged(base, main, branch, true);
        expect(kept.notices).toEqual(fresh.notices);
        expect(kept.values).toEqual(fresh.values);
      }
    },
    60_000,
  );
});

/** A one-sheet model of these cells, by A1-style row and column: formulas start with "=". */
function book(cells: Array<[r: number, c: number, content: number | string]>): Workbook {
  const sheet = {
    name: 'S',
    rowCount: 0,
    colCount: 0,
    cells: {} as WorkbookModel['sheets'][0]['cells'],
  };
  for (const [r, c, content] of cells) {
    sheet.cells[cellKey(r, c)] =
      typeof content === 'string' && content.startsWith('=')
        ? { r, c, formula: content.slice(1), value: 0 }
        : { r, c, value: content };
    sheet.rowCount = Math.max(sheet.rowCount, r);
    sheet.colCount = Math.max(sheet.colCount, c);
  }
  return complete({ sheets: [sheet] });
}

const valueAt = (model: WorkbookModel, r: number, c: number) =>
  model.sheets[0].cells[cellKey(r, c)]?.value;

/** ISFORMULA and FORMULATEXT of B2, holding `b2`. */
const formulaOf = (b2: number | string) =>
  book([
    [1, 1, '=ISFORMULA(B2)'],
    [1, 2, '=FORMULATEXT(B2)'],
    [2, 2, b2],
  ]);

/** Stands in for an engine call that throws. */
const broken = (): never => {
  throw new Error('broken');
};

/** A value and three times it. */
const tripled = (value: number): EngineContent => ({
  sheets: [['S', [[value, '=A1*3']]] as const],
  namesKey: '',
  addNames: () => undefined,
});

/** Thirty rows of a formula over two 20,000-row ranges, times `factor`. */
const largeRanges = (factor: number): EngineContent => ({
  sheets: [
    [
      'S',
      [
        ...Array.from({ length: 30 }, (_, i) => [
          i + 1,
          `=SUMPRODUCT(A1:A20000,A1:A20000)*${factor}`,
        ]),
        ...Array.from({ length: 19_970 }, (_, i) => [i + 31]),
      ],
    ],
  ],
  namesKey: '',
  addNames: () => undefined,
});

/** One formula over a three-cell range, times `factor`. */
const smallRanges = (factor: number): EngineContent => ({
  sheets: [['S', [[1, `=SUM(A1:A3)*${factor}`], [2], [3]]]],
  namesKey: '',
  addNames: () => undefined,
});

/**
 * A workbook of `sheets` (each a value in A1 and a formula in B1 using the name "rate" of its own
 * sheet), and "rate" defined on the last sheet only and in the workbook as a whole.
 */
function scopedNames(sheets: string[], value: number): Workbook {
  const last = sheets.at(-1) as string;
  return complete({
    sheets: sheets.map((name, i) => ({
      name,
      rowCount: 1,
      colCount: 2,
      cells: {
        [cellKey(1, 1)]: { r: 1, c: 1, value: value + i },
        [cellKey(1, 2)]: { r: 1, c: 2, formula: 'rate*2', value: 0 },
      },
    })),
    names: [
      { name: 'rate', scope: last, formula: `'${last}'!$A$1` },
      { name: 'rate', formula: `'${sheets[0]}'!$A$1` },
    ],
  });
}

// the twentieth review, must 2: a reload removed a sheet's names by the sheet's place, not its id;
// after one reload the two differ, the next reload threw and the workbook was refused
describe('a kept engine used for workbooks one after another', () => {
  it('gives each what a fresh engine gives, with names local to sheets, and never falls back', () => {
    const books = [
      scopedNames(['A', 'B', 'C'], 1),
      scopedNames(['P', 'Q'], 10),
      scopedNames(['X', 'Y', 'Z', 'W'], 100),
      scopedNames(['P', 'Q'], 20),
    ];
    const counts = { ...engineUpdates };
    const kept = books.map((one) => valuesOf(recalcModel(one).model));
    expect(engineUpdates.reloaded - counts.reloaded).toBeGreaterThanOrEqual(3);
    expect(engineUpdates.fellBack).toBe(counts.fellBack);
    keeping.on = false;
    expect(kept).toEqual(books.map((one) => valuesOf(recalcModel(one).model)));
    // the last sheet reads its own rate (its A1), the others the workbook's (the first sheet's A1)
    expect(kept[3]).toMatchObject({ 'P!1:2': [40, false], 'Q!1:2': [42, false] });
  });

  it('builds an engine afresh when the kept one throws, rather than failing', () => {
    const first = engineHolding('throws', config(false), tripled(2));
    releaseEngine(first, true);
    // whatever the kept engine is next asked to do throws
    first.removeSheet = broken;
    first.setCellContents = broken;
    const counts = { ...engineUpdates };
    const content: EngineContent = {
      sheets: [['Other', [[7, '=A1*3']]]],
      namesKey: '',
      addNames: () => undefined,
    };
    const hf = engineHolding('throws', config(false), content);
    try {
      expect(engineUpdates.fellBack).toBe(counts.fellBack + 1);
      expect(hf).not.toBe(first);
      expect(hf.getCellValue({ sheet: hf.getSheetId('Other') as number, row: 0, col: 1 })).toBe(21);
    } finally {
      releaseEngine(hf, true);
    }
  });
});

describe('updating the kept engine', () => {
  it('writes only the rows that changed, and recomputes what they feed', () => {
    const rows = Array.from({ length: 200 }, (_, i): Array<[number, number, number | string]> => [
      [i + 1, 1, i + 1],
      [i + 1, 2, `=A${i + 1}*2`],
    ]).flat();
    const before = book([...rows, [201, 2, '=SUM(B1:B200)']]);
    recalcModel(before);
    const after = book([
      ...rows.filter(([r, c]) => !(r === 7 && c === 1)),
      [7, 1, 1000],
      [201, 2, '=SUM(B1:B200)'],
    ]);
    const counts = { ...engineUpdates };
    const result = recalcModel(after).model;
    expect(engineUpdates.built).toBe(counts.built);
    // the engine counting the work (its sheets' names only) and the calculation's
    expect(engineUpdates.updated).toBe(counts.updated + 2);
    expect(engineUpdates.rowsWritten - counts.rowsWritten).toBe(1);
    expect(valueAt(result, 7, 2)).toBe(2000);
    expect(valueAt(result, 201, 2)).toBe(200 * 201 - 2 * 7 + 2000);
  });

  // the bar's applyEdits case: 194 rows of SUMPRODUCT over 20,000-row ranges took 37 s to write, 1.2 s to build
  it('is not updated when the rows written hold formulas over large ranges: those are slow to take out', () => {
    const settings = config(false);
    releaseEngine(engineHolding('large ranges', settings, largeRanges(1)), true);
    const counts = { ...engineUpdates };
    const hf = engineHolding('large ranges', settings, largeRanges(2));
    try {
      expect(engineUpdates.updated).toBe(counts.updated);
      expect(engineUpdates.rowsWritten).toBe(counts.rowsWritten);
      const sheet = hf.getSheetId('S') as number;
      const n = 20_000;
      expect(hf.getCellValue({ sheet, row: 0, col: 1 })).toBe(
        ((n * (n + 1) * (2 * n + 1)) / 6) * 2,
      );
    } finally {
      releaseEngine(hf, true);
    }
  });

  // the twentieth review, not reached: either side of MOST_RANGE_CELLS (400,000), counted before and after
  it.each([
    ['199,999 rows, 399,998 cells in all: updated', 199_999, 1],
    ['200,001 rows, 400,002 cells in all: built afresh', 200_001, 0],
  ])('a row with a formula over %s', (_what, rows, updates) => {
    const content = (factor: number): EngineContent => ({
      sheets: [['S', [[1, `=SUM(A1:A${rows})*${factor}`], [2], [3]]]],
      namesKey: '',
      addNames: () => undefined,
    });
    const settings = config(false);
    releaseEngine(engineHolding(`threshold ${rows}`, settings, content(1)), true);
    const counts = { ...engineUpdates };
    const hf = engineHolding(`threshold ${rows}`, settings, content(2));
    try {
      expect(engineUpdates.updated - counts.updated).toBe(updates);
      expect(hf.getCellValue({ sheet: hf.getSheetId('S') as number, row: 0, col: 1 })).toBe(12);
    } finally {
      releaseEngine(hf, true);
    }
  });

  // the twentieth review, not reached: a volatile function, or one reading a place made at run time
  it.each([
    // a place made at run time keeps Excel's value, marked (recalc.ts), kept engine or not
    ['INDIRECT', '=INDIRECT("A"&C1)', [0, true]],
    ['OFFSET', '=OFFSET(A1,C1-1,0)', [0, true]],
    ['INDEX', '=INDEX(A1:A3,C1)', [30, false]],
    ['TODAY', '=TODAY()-TODAY()+INDEX(A1:A3,C1)', [30, false]],
    ['RAND', '=ROUND(RAND(),0)*0+INDEX(A1:A3,C1)', [30, false]],
  ])('updated, %s gives what a fresh engine gives', (_what, formula, expected) => {
    const at = (c1: number) =>
      book([
        [1, 1, 10],
        [2, 1, 20],
        [3, 1, 30],
        [1, 3, c1],
        [1, 2, formula],
      ]);
    recalcModel(at(1));
    const counts = { ...engineUpdates };
    const kept = valuesOf(recalcModel(at(3)).model);
    expect(engineUpdates.updated).toBeGreaterThan(counts.updated);
    keeping.on = false;
    const fresh = valuesOf(recalcModel(at(3)).model);
    expect(kept).toEqual(fresh);
    expect(kept['S!1:2']).toEqual(expected);
  });

  it('is updated when the rows written hold formulas over small ranges', () => {
    const settings = config(false);
    releaseEngine(engineHolding('small ranges', settings, smallRanges(1)), true);
    const counts = { ...engineUpdates };
    const hf = engineHolding('small ranges', settings, smallRanges(2));
    try {
      expect(engineUpdates.updated).toBe(counts.updated + 1);
      expect(hf.getCellValue({ sheet: hf.getSheetId('S') as number, row: 0, col: 1 })).toBe(12);
    } finally {
      releaseEngine(hf, true);
    }
  });

  // graph-trust.ts: the graph misses FORMULATEXT's and ISFORMULA's edge when a constant becomes a formula
  it('recomputes a formula whose function the graph does not follow whole', () => {
    expect(valueAt(recalcModel(formulaOf(5)).model, 1, 1)).toBe(false);
    const result = recalcModel(formulaOf('=1+1')).model;
    expect(valueAt(result, 1, 1)).toBe(true);
    expect(valueAt(result, 1, 2)).toBe('=1+1');
  });

  it('gives a workbook of other sheets a reloaded engine, with the values a fresh one gives', () => {
    recalcModel(
      book([
        [1, 1, 2],
        [1, 2, '=A1*3'],
      ]),
    );
    const other = complete({
      sheets: [
        {
          name: 'T',
          rowCount: 1,
          colCount: 2,
          cells: {
            '1:1': { r: 1, c: 1, value: 4 },
            '1:2': { r: 1, c: 2, formula: 'A1+1', value: 0 },
          },
        },
      ],
      names: [{ name: 'Four', formula: 'T!$A$1' }],
    });
    const kept = recalcModel(other).model;
    keeping.on = false;
    expect(valuesOf(kept)).toEqual(valuesOf(recalcModel(other).model));
    expect(kept.sheets[0].cells['1:2'].value).toBe(5);
  });

  it('does not use again an engine a use did not hand back healthy', () => {
    const first = engineHolding('test', config(false), tripled(2));
    releaseEngine(first, false);
    const counts = { ...engineUpdates };
    const second = engineHolding('test', config(false), tripled(4));
    expect(engineUpdates.built).toBe(counts.built + 1);
    expect(second.getCellValue({ sheet: 0, row: 0, col: 1 })).toBe(12);
    releaseEngine(second, true);
    // handed back healthy: updated next time
    const third = engineHolding('test', config(false), tripled(5));
    expect(engineUpdates.updated).toBe(counts.updated + 1);
    expect(third.getCellValue({ sheet: 0, row: 0, col: 1 })).toBe(15);
    // held: a second use gets one of its own, the first untouched
    const fourth = engineHolding('test', config(false), tripled(6));
    expect(fourth).not.toBe(third);
    expect(third.getCellValue({ sheet: 0, row: 0, col: 1 })).toBe(15);
    expect(fourth.getCellValue({ sheet: 0, row: 0, col: 1 })).toBe(18);
    releaseEngine(fourth, true);
    releaseEngine(third, true);
  });
});

/** A1:A3 numbers from `n`; a spill of them in row 5 from column `at`; B1 reading A1. */
const spilling = (n: number, at: number): EngineContent => {
  const row5: Array<number | string | null> = Array.from({ length: at }, () => null);
  row5[at - 1] = '=TRANSPOSE(A1:A3)';
  return {
    sheets: [['S', [[n, '=A1*2'], [n + 1], [n + 2], [], row5]]],
    namesKey: '',
    addNames: () => undefined,
  };
};

/** The values an engine gives for S. */
const valuesIn = (hf: ReturnType<typeof engineHolding>) =>
  JSON.stringify(hf.getSheetValues(hf.getSheetId('S') as number));

/** S with no spill, T with one: an update reaching S alone. */
const plain = (n: number): EngineContent => ({
  sheets: [
    ['S', [[n, '=A1*2']]],
    ['T', [[1], [2], [3], ['=TRANSPOSE(A1:A3)']]],
  ],
  namesKey: '',
  addNames: () => undefined,
});

// the twenty-first review, a minor: random updates left spills short (g03, g04); an update that
// reaches a sheet where a formula spills is set aside for an engine built fresh
describe('a kept engine and formulas that spill', () => {
  it('gives, step by step, what an engine built fresh gives, and builds one where a spill is', () => {
    const steps = [spilling(1, 1), spilling(5, 1), spilling(5, 2), spilling(9, 3), spilling(2, 1)];
    const settings = config(false);
    const counts = { ...engineUpdates };
    const kept = steps.map((content) => {
      const hf = engineHolding('spills', settings, content);
      try {
        return valuesIn(hf);
      } finally {
        releaseEngine(hf, true);
      }
    });
    expect(engineUpdates.spillRebuilt - counts.spillRebuilt).toBe(steps.length - 1);
    keeping.on = false;
    expect(kept).toEqual(
      steps.map((content) => {
        const hf = engineHolding('spills', settings, content);
        try {
          return valuesIn(hf);
        } finally {
          releaseEngine(hf, true);
        }
      }),
    );
  });

  it('still updates in place a sheet with no spill', () => {
    const settings = config(false);
    releaseEngine(engineHolding('no spill here', settings, plain(1)), true);
    const counts = { ...engineUpdates };
    const hf = engineHolding('no spill here', settings, plain(4));
    try {
      expect(engineUpdates.updated).toBe(counts.updated + 1);
      expect(engineUpdates.spillRebuilt).toBe(counts.spillRebuilt);
      expect(hf.getCellValue({ sheet: hf.getSheetId('S') as number, row: 0, col: 1 })).toBe(8);
    } finally {
      releaseEngine(hf, true);
    }
  });
});

// the twenty-first review, not reached: tables in a sequence of workbooks on one kept engine
/** A table of `rows` amounts from `from` in A2:A…, its header in A1, and its total read by name in C1. */
function withTable(rows: number, from: number): Workbook {
  const cells: Array<[number, number, number | string]> = [[1, 1, 'Amt']];
  for (let k = 0; k < rows; k++) cells.push([k + 2, 1, from + k]);
  cells.push([1, 3, '=SUM(Sales[Amt])']);
  const one = book(cells);
  return {
    ...one,
    tables: [
      {
        name: 'Sales',
        sheet: 'S',
        r1: 1,
        c1: 1,
        r2: rows + 1,
        c2: 1,
        columns: ['Amt'],
        headerRows: 1,
        totalsRows: 0,
      },
    ],
  } as Workbook;
}

describe('a kept engine used for workbooks with tables, one after another', () => {
  it('gives each what a fresh engine gives', () => {
    const books = [withTable(3, 1), withTable(5, 10), withTable(2, 100), withTable(5, 11)];
    const kept = books.map((one) => valuesOf(recalcModel(one).model));
    keeping.on = false;
    expect(kept).toEqual(books.map((one) => valuesOf(recalcModel(one).model)));
    expect(kept.map((values) => values['S!1:3'])).toEqual([
      [6, false],
      [60, false],
      [201, false],
      [65, false],
    ]);
  });
});
