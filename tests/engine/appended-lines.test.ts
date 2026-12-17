/**
 * Both sides adding content past the end of the data (the ninth review, item
 * 4, the cases as the specification):
 * (a) Main types below the data, the draft adds a row: nothing moves, and a
 *     table the draft grew is as the draft grew it;
 * (b) the same row, different cells: their union, nothing moves;
 * (c) the same cells written differently (two records in one row): both are
 *     kept, Main's where Main put them and the draft's after Main's last
 *     line, with a notice; a table either grew over its record covers both;
 * (d) the same row on both sides: one row.
 * An empty line is never an appended line, and a table's range never grows
 * over a line neither side put in it. A table a side grew over its records
 * reaches the last record either side added in its columns, as Excel grows a
 * table over a row typed right below it (the tenth review, should 3: this
 * test pinned it to the draft's own rows before).
 *
 * Generated: each side types cells past the end, in rows (and, apart, in
 * columns), the draft growing the table over its rows when it adds them
 * right below; where every typed cell lands and the table's range are worked
 * out here from the rule, apart from the engine.
 */
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import {
  cellKey,
  type CellModel,
  type TableRange,
  type Workbook,
} from '../../src/engine/xlsx/types';

/** Rows (or columns) of the starting point's data: a header and three records, in A:B. */
const END = { rows: 4, cols: 2 };

interface Typed {
  r: number;
  c: number;
  value: string | number;
}

const TABLE: TableRange = {
  name: 'Sales',
  sheet: 'S',
  r1: 1,
  c1: 1,
  r2: END.rows,
  c2: END.cols,
  columns: ['Name', 'Amt'],
  headerRows: 1,
};

function bookOf(typed: Typed[], table: TableRange | undefined): Workbook {
  const cells: Record<string, CellModel> = {};
  const put = (r: number, c: number, value: string | number) => {
    cells[cellKey(r, c)] = { r, c, value };
  };
  put(1, 1, 'Name');
  put(1, 2, 'Amt');
  ['a', 'b', 'c'].forEach((name, i) => {
    put(i + 2, 1, name);
    put(i + 2, 2, i + 1);
  });
  for (const cell of typed) put(cell.r, cell.c, cell.value);
  const all = Object.values(cells);
  return {
    sheets: [
      {
        name: 'S',
        rowCount: Math.max(...all.map((cell) => cell.r)),
        colCount: Math.max(...all.map((cell) => cell.c)),
        cells,
      },
    ],
    date1904: false,
    precisionAsDisplayed: false,
    tables: table ? [table] : [],
  };
}

/** Where each side's typed cells land, and whether the draft's moved after Main's (rows). */
function expectedRows(
  main: Typed[],
  draft: Typed[],
  end = END.rows,
): { cells: Map<string, string | number>; shift: number } {
  const at = (cell: Typed) => cellKey(cell.r, cell.c);
  const mainAt = new Map(main.map((cell) => [at(cell), cell.value]));
  const clash = draft.some((cell) => mainAt.has(at(cell)) && mainAt.get(at(cell)) !== cell.value);
  const cells = new Map(mainAt);
  if (!clash) {
    for (const cell of draft) cells.set(at(cell), cell.value);
    return { cells, shift: 0 };
  }
  // the draft's lines from its first with content, after Main's last line, but for a line
  // Main added alike at the same place, which is one line; the rest close up
  const lineOf = (typed: Typed[], r: number) =>
    JSON.stringify(
      typed
        .filter((cell) => cell.r === r)
        .map((cell) => [cell.c, cell.value])
        .toSorted(),
    );
  const mainLast = Math.max(end, ...main.map((cell) => cell.r));
  const draftRows = [...new Set(draft.map((cell) => cell.r))].toSorted((a, b) => a - b);
  const twins = new Set(draftRows.filter((r) => lineOf(main, r) === lineOf(draft, r)));
  const last = Math.max(...draftRows);
  const kept = Array.from({ length: last - end }, (_, i) => end + 1 + i).filter(
    (r) => !twins.has(r),
  );
  const first = kept.findIndex((r) => draftRows.includes(r));
  const placed = new Map(kept.slice(first).map((r, i) => [r, mainLast + 1 + i]));
  for (const cell of draft)
    if (placed.has(cell.r)) cells.set(cellKey(placed.get(cell.r) ?? 0, cell.c), cell.value);
  return {
    cells,
    shift:
      (placed.get(draftRows.find((r) => placed.has(r)) ?? 0) ?? 0) -
      (draftRows.find((r) => placed.has(r)) ?? 0),
  };
}

/**
 * The records both sides added under one key (column A, which keys the
 * starting point's a, b, c) with a column both wrote differently: each is
 * asked (the eighteenth review, should 10), and kept twice by default, where
 * the rule above places them. A record holds more than its key; Main's
 * record pairs with the draft's first of that key.
 */
function expectedSameKey(main: Typed[], draft: Typed[]): string[] {
  const lineOf = (typed: Typed[], r: number) =>
    new Map(typed.filter((cell) => cell.r === r).map((cell) => [cell.c, String(cell.value)]));
  const rows = (typed: Typed[]) =>
    [...new Set(typed.map((cell) => cell.r))].toSorted((a, b) => a - b);
  const keyOf = (typed: Typed[], r: number) => {
    const value = typed.find((cell) => cell.r === r && cell.c === 1)?.value;
    return typeof value === 'string' ? value : undefined;
  };
  const ids: string[] = [];
  for (const mainLine of rows(main)) {
    const key = keyOf(main, mainLine);
    if (key === undefined) continue;
    const branchLine = rows(draft).find((r) => keyOf(draft, r) === key);
    if (branchLine === undefined) continue;
    const ours = lineOf(main, mainLine);
    const theirs = lineOf(draft, branchLine);
    if (ours.size < 2 || theirs.size < 2) continue;
    if ([...ours].some(([c, text]) => theirs.has(c) && theirs.get(c) !== text))
      ids.push(`rowaddadd|S|${mainLine}|${branchLine}|string${key}`);
  }
  return ids;
}

/** The same, along columns. */
function expectedCols(
  main: Typed[],
  draft: Typed[],
): { cells: Map<string, string | number>; shift: number } {
  const flip = (cells: Typed[]) => cells.map((cell) => ({ ...cell, r: cell.c, c: cell.r }));
  const flipped = expectedRows(flip(main), flip(draft), END.cols);
  const cells = new Map<string, string | number>();
  for (const [key, value] of flipped.cells) {
    const [r, c] = key.split(':').map(Number);
    cells.set(cellKey(c, r), value);
  }
  return { cells, shift: flipped.shift };
}

const values = fc.oneof(fc.constantFrom('x', 'y', 'note'), fc.integer({ min: 1, max: 3 }));

/** Cells typed past the end along rows (rows 5 to 9, columns A to F), at distinct places. */
const rowCells = fc.uniqueArray(
  fc.record({
    r: fc.integer({ min: 5, max: 9 }),
    c: fc.integer({ min: 1, max: 6 }),
    value: values,
  }),
  { maxLength: 5, selector: (cell) => cellKey(cell.r, cell.c) },
);

/** Cells typed past the end along columns (columns C to G, rows 1 to 4). */
const colCells = fc.uniqueArray(
  fc.record({
    r: fc.integer({ min: 1, max: 4 }),
    c: fc.integer({ min: 3, max: 7 }),
    value: values,
  }),
  { maxLength: 5, selector: (cell) => cellKey(cell.r, cell.c) },
);

const cellsOf = (book: Workbook) => book.sheets[0].cells;

/** A record (a name and an amount) in row r. */
const record = (r: number, name: string, amount: number): Typed[] => [
  { r, c: 1, value: name },
  { r, c: 2, value: amount },
];

describe('lines both sides add past the end', () => {
  it('rows: every typed cell lands where the rule puts it, and the table covers its own rows', () => {
    fc.assert(
      fc.property(rowCells, rowCells, fc.integer({ min: 0, max: 2 }), (main, draftTyped, grown) => {
        // the draft may first add `grown` records right below and grow the table over them
        const records: Typed[] = Array.from({ length: grown }, (_, i) => [
          { r: END.rows + 1 + i, c: 1, value: `new ${i}` },
          { r: END.rows + 1 + i, c: 2, value: 10 + i },
        ]).flat();
        const draft = [
          ...records,
          ...draftTyped.filter(
            (cell) => !records.some((one) => one.r === cell.r && one.c === cell.c),
          ),
        ];
        const table = grown ? { ...TABLE, r2: END.rows + grown } : TABLE;
        const result = xlsxEngine.merge(
          bookOf([], TABLE),
          bookOf(main, TABLE),
          bookOf(draft, table),
          {},
        );
        const want = expectedRows(main, draft);
        const got = cellsOf(result.model as Workbook);
        // the only question is a key both added with different values (should 10)
        expect(result.conflicts.map((one) => one.id).toSorted()).toEqual(
          expectedSameKey(main, draft).toSorted(),
        );
        for (const [key, value] of want.cells)
          expect(got[key]?.value, `${key} after ${JSON.stringify({ main, draft })}`).toBe(value);
        // nothing else past the end
        const extra = Object.keys(got).filter(
          (key) => Number(key.split(':')[0]) > END.rows && !want.cells.has(key),
        );
        expect(extra).toEqual([]);
        const sales = result.model.tables?.find((one) => one.name === 'Sales');
        // grown over all its records, it reaches the last line with content in its columns
        // (should 3); a table the draft left short of its own typing stays as the draft left it
        const inTable = [...want.cells.keys()]
          .map((key) => key.split(':').map(Number))
          .filter(([r, c]) => r > END.rows && c <= TABLE.c2)
          .map(([r]) => r);
        const leftShort = draft.some((cell) => cell.r > END.rows + grown && cell.c <= TABLE.c2);
        const own = END.rows + grown + (grown ? want.shift : 0);
        expect(sales?.r2).toBe(grown && !leftShort ? Math.max(own, ...inTable) : own);
        if (want.shift)
          expect(result.notices?.some((notice) => notice.includes('both are kept'))).toBe(true);
      }),
      { numRuns: 300 },
    );
  });

  it('columns: every typed cell lands where the rule puts it', () => {
    fc.assert(
      fc.property(colCells, colCells, (main, draft) => {
        const result = xlsxEngine.merge(
          bookOf([], undefined),
          bookOf(main, undefined),
          bookOf(draft, undefined),
          {},
        );
        const want = expectedCols(main, draft);
        const got = cellsOf(result.model as Workbook);
        for (const [key, value] of want.cells)
          expect(got[key]?.value, `${key} after ${JSON.stringify({ main, draft })}`).toBe(value);
        const extra = Object.keys(got).filter(
          (key) => Number(key.split(':')[1]) > END.cols && !want.cells.has(key),
        );
        expect(extra).toEqual([]);
      }),
      { numRuns: 300 },
    );
  });

  it('the review’s cases', () => {
    const merge = (main: Typed[], draft: Typed[], draftTable = TABLE) =>
      xlsxEngine.merge(bookOf([], TABLE), bookOf(main, TABLE), bookOf(draft, draftTable), {});
    // (a) Main types G6; the draft adds row 5 and grows the table over it
    const a = merge([{ r: 6, c: 7, value: 1 }], record(5, 'd', 10), { ...TABLE, r2: 5 });
    expect(cellsOf(a.model as Workbook)[cellKey(5, 1)]?.value).toBe('d');
    expect(cellsOf(a.model as Workbook)[cellKey(6, 7)]?.value).toBe(1);
    expect(a.model.tables?.[0].r2).toBe(5);
    // (b) Main H5, the draft A5:C5: their union in row 5
    const b = merge(
      [{ r: 5, c: 8, value: 'h' }],
      [...record(5, 'd', 10), { r: 5, c: 3, value: 'x' }],
    );
    expect(Object.keys(cellsOf(b.model as Workbook)).filter((key) => key.startsWith('5:'))).toEqual(
      expect.arrayContaining(['5:1', '5:2', '5:3', '5:8']),
    );
    // (c) two records in row 5: Main's in row 5, the draft's in row 6, the table over both
    const c = merge(record(5, 'm', 7), record(5, 'd', 10), { ...TABLE, r2: 5 });
    expect(cellsOf(c.model as Workbook)[cellKey(5, 1)]?.value).toBe('m');
    expect(cellsOf(c.model as Workbook)[cellKey(6, 1)]?.value).toBe('d');
    expect(c.model.tables?.[0].r2).toBe(6);
    expect(c.notices?.join(' ')).toContain('row 6');
    // (d) the same record on both sides: one row
    const d = merge(record(5, 'd', 10), record(5, 'd', 10));
    expect(cellsOf(d.model as Workbook)[cellKey(5, 1)]?.value).toBe('d');
    expect(cellsOf(d.model as Workbook)[cellKey(6, 1)]).toBeUndefined();
  });

  // the round-18 clean copy (seed -500425038, path 46:12:15:22): Main adds y in row 7 with D7=1,
  // the draft adds y in row 8 with D8=2. One key added twice with different values is asked
  // (should 10), and kept twice by default, each in its own row as typed
  it('a key both sides added with different values is asked, and both rows kept by default', () => {
    const main: Typed[] = [
      { r: 7, c: 4, value: 1 },
      { r: 7, c: 1, value: 'y' },
    ];
    const draft: Typed[] = [
      { r: 8, c: 1, value: 'y' },
      { r: 8, c: 4, value: 2 },
    ];
    const merge = (resolutions: Record<string, string>) =>
      xlsxEngine.merge(bookOf([], TABLE), bookOf(main, TABLE), bookOf(draft, TABLE), resolutions);
    const asked = merge({});
    expect(asked.conflicts.map((one) => one.id)).toEqual(['rowaddadd|S|7|8|stringy']);
    const both = cellsOf(asked.model as Workbook);
    expect([both[cellKey(7, 1)]?.value, both[cellKey(7, 4)]?.value]).toEqual(['y', 1]);
    expect([both[cellKey(8, 1)]?.value, both[cellKey(8, 4)]?.value]).toEqual(['y', 2]);
    expect(asked.model.tables?.[0].r2).toBe(END.rows);
    // Main's row alone
    const mains = cellsOf(merge({ 'rowaddadd|S|7|8|stringy': 'main' }).model as Workbook);
    expect(mains[cellKey(7, 4)]?.value).toBe(1);
    expect(Object.values(mains).filter((cell) => cell.value === 'y')).toHaveLength(1);
  });
});
