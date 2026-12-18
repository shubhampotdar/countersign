/**
 * Row keys (E5): a column the person chose to match a sheet's rows by pairs
 * each record with the row holding its value, however the rest of the row
 * changed, and the comparison says how the rows were matched
 * (`SheetDiff.rowMatching`): by which column, whether the person chose it,
 * the columns that could key the rows, and a chosen column that cannot (a
 * value twice, a record without one, nothing in it), the rows then matched as
 * they would be without it.
 */
import ExcelJS from 'exceljs';
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { buildDiffContext, diffWorkbooks, type RowKey } from '../../src/engine/xlsx/diff';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { sideMoves } from '../../src/engine/xlsx/moves';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Value = string | number | '';
type Row = Value[];
const LETTERS = 'ABCDEFGHIJ';

function cell(at: string, value: Value): string {
  if (value === '') return '';
  if (typeof value === 'number') return `<c r="${at}"><v>${value}</v></c>`;
  return `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`;
}

function book(rows: Row[]): Buffer {
  const xml = rows
    .map((row, r) => {
      const cells = row.map((v, c) => cell(`${LETTERS[c]}${r + 1}`, v)).join('');
      return cells ? `<row r="${r + 1}">${cells}</row>` : '';
    })
    .join('');
  return buildZip(workbookParts([worksheet(`<sheetData>${xml}</sheetData>`)]));
}

const parse = (rows: Row[]): Promise<WorkbookModel> => xlsxEngine.parse(book(rows));

/**
 * Each old row (1-based) and the new row holding its record: paired in place, or moved (the
 * alignment keeps rows in order, a record moved past others is found after it, moves.ts).
 */
async function pairing(a: Row[], b: Row[], rowKeys: RowKey[] = []): Promise<Map<number, number>> {
  const [from, to] = [await parse(a), await parse(b)];
  const ctx = buildDiffContext(from, to, undefined, rowKeys);
  const alignment = ctx.alignments.get(0);
  const out = new Map<number, number>();
  if (!alignment) return out;
  for (const pair of alignment.rows)
    if (pair.a !== null && pair.b !== null) out.set(pair.a + 1, pair.b + 1);
  const moves = sideMoves(
    from.sheets[0],
    to.sheets[0],
    alignment.rows,
    alignment.cols,
    alignment.keys?.movedBy,
  );
  for (const [row, move] of moves) out.set(row, move.row);
  return out;
}

async function matching(a: Row[], b: Row[], rowKeys: RowKey[] = []) {
  const diff = diffWorkbooks(await parse(a), await parse(b), undefined, { rowKeys });
  return diff.sheets[0].rowMatching;
}

const HEAD: Row = ['ID', 'Name', 'Region', 'Amount'];

/** An invoice: its number, its date, a status alike down the column, its amount. */
const inv = (id: number, amount: number): Row => [id, 46_000 + id - 1000, 'Open', amount];

describe('a chosen key column', () => {
  it('pairs every record with the row holding its id, the rest of each row changed', async () => {
    // numbered ids, every other cell of each record retyped, the records sorted anew
    const base: Row[] = [
      HEAD,
      [101, 'Ash', 'North', 10],
      [205, 'Birch', 'South', 20],
      [312, 'Cedar', 'East', 30],
      [418, 'Dogwood', 'West', 40],
      [527, 'Elm', 'North', 50],
    ];
    const next: Row[] = [
      HEAD,
      [418, 'Fir', 'Central', 41],
      [205, 'Gum', 'Coast', 21],
      [527, 'Hazel', 'Uplands', 51],
      [101, 'Ivy', 'Lowlands', 11],
      [312, 'Juniper', 'Islands', 31],
    ];
    const paired = await pairing(base, next, [{ sheet: 's1', column: 1 }]);
    for (let r = 2; r <= 6; r++) {
      const at = paired.get(r);
      expect(at, `row ${r}`).toBeDefined();
      expect(next[(at as number) - 1][0]).toBe(base[r - 1][0]);
    }
    expect(await matching(base, next, [{ sheet: 'S1', column: 1 }])).toEqual({
      by: 'key',
      uncertain: [],
      key: { column: 1, header: 'ID', named: true },
      keyable: [
        // every name and amount retyped: those columns would pair nothing, so none is offered
        { column: 1, header: 'ID', kind: 'number' },
      ],
      keyNotUsed: null,
    });
  });

  it('any table, sorted and edited, pairs each record with itself', async () => {
    const records = fc
      .uniqueArray(fc.integer({ min: 1, max: 9_999 }), { minLength: 3, maxLength: 12 })
      .chain((ids) =>
        fc.record({
          ids: fc.constant(ids),
          order: fc.shuffledSubarray(ids, { minLength: ids.length, maxLength: ids.length }),
          dropped: fc.subarray(ids, { maxLength: Math.max(0, ids.length - 3) }),
          added: fc.uniqueArray(fc.integer({ min: 10_000, max: 19_999 }), { maxLength: 3 }),
          names: fc.array(fc.constantFrom('a', 'b', 'c', 'd'), {
            minLength: 32,
            maxLength: 32,
          }),
        }),
      );
    await fc.assert(
      fc.asyncProperty(records, async ({ ids, order, dropped, added, names }) => {
        const name = (i: number, round: number) => `${names[(i * 7 + round) % 32]}${i}-${round}`;
        const base: Row[] = [HEAD, ...ids.map((id, i): Row => [id, name(i, 0), 'R', i])];
        const kept = order.filter((id) => !dropped.includes(id));
        const rows: Row[] = [...kept, ...added].map((id, i): Row => [id, name(i, 1), 'S', i + 100]);
        const next: Row[] = [HEAD, ...rows];
        const paired = await pairing(base, next, [{ sheet: 'S1', column: 1 }]);
        for (let r = 2; r <= base.length; r++) {
          const id = base[r - 1][0] as number;
          const at = paired.get(r);
          if (kept.includes(id)) expect(next[(at ?? 0) - 1]?.[0]).toBe(id);
          else expect(at === undefined || next[at - 1][0] !== id).toBe(true);
        }
      }),
      { numRuns: 60 },
    );
  });

  it('a column with a value twice, a record without one or nothing in it keys nothing, and says why', async () => {
    const base: Row[] = [
      HEAD,
      [1, 'Ash', 'North', 10],
      [2, 'Birch', 'North', 20],
      [3, 'Cedar', 'South', 30],
      [4, '', 'East', 40],
    ];
    const next: Row[] = [HEAD, ...base.slice(1).toReversed()];
    expect((await matching(base, next, [{ sheet: 'S1', column: 3 }]))?.keyNotUsed).toEqual({
      column: 3,
      header: 'Region',
      why: 'repeats',
    });
    expect((await matching(base, next, [{ sheet: 'S1', column: 2 }]))?.keyNotUsed).toEqual({
      column: 2,
      header: 'Name',
      why: 'empty',
    });
    const missing = await matching(base, next, [{ sheet: 'S1', column: 7 }]);
    expect(missing?.keyNotUsed).toEqual({ column: 7, header: '', why: 'missing' });
    expect(missing?.by).toBe((await matching(base, next))?.by);
    // every amount retyped: each value once, but none in both versions, so the key pairs nothing
    const retyped: Row[] = [
      HEAD,
      [3, 'Cedar', 'South', 31],
      [1, 'Ash', 'North', 11],
      [2, 'Birch', 'North', 21],
      [4, '', 'East', 41],
    ];
    expect((await matching(base, retyped, [{ sheet: 'S1', column: 4 }]))?.keyNotUsed).toEqual({
      column: 4,
      header: 'Amount',
      why: 'unmatched',
    });
    // a chosen column for another sheet changes nothing here
    expect((await matching(base, next, [{ sheet: 'Other', column: 3 }]))?.keyNotUsed).toBeNull();
  });

  it('the rows pair as without a key when the chosen column cannot key them', async () => {
    const base: Row[] = [
      HEAD,
      [1, 'Ash', 'North', 10],
      [2, 'Birch', 'North', 20],
      [3, 'Cedar', 'South', 30],
    ];
    const next: Row[] = [
      HEAD,
      [3, 'Cedar', 'South', 30],
      [1, 'Ash', 'North', 11],
      [2, 'Birch', 'North', 20],
    ];
    expect(await pairing(base, next, [{ sheet: 'S1', column: 3 }])).toEqual(
      await pairing(base, next),
    );
  });
});

describe('the comparison says how rows were matched', () => {
  it('a key the engine found itself, where it paired rows, is reported as not chosen', async () => {
    // invoices keyed by number, the status alike down the column: 1002 deleted and 1009 added
    // after 1003 read by content as 1002 edited into 1003 and 1003 into 1009
    const head: Row = ['Invoice', 'Date', 'Status', 'Amount'];
    const base: Row[] = [head, inv(1001, 100), inv(1002, 200), inv(1003, 300), inv(1004, 400)];
    const next: Row[] = [head, inv(1001, 100), inv(1003, 300), inv(1009, 250), inv(1004, 400)];
    const found = await matching(base, next);
    expect(found?.by).toBe('key');
    expect(found?.key).toEqual({ column: 1, header: 'Invoice', named: false });
    expect(found?.keyNotUsed).toBeNull();
    const paired = await pairing(base, next);
    expect(paired.get(3)).toBeUndefined();
    expect(paired.get(4)).toBe(3);
  });

  it('rows of nothing alike pair by content, with no key', async () => {
    const base: Row[] = [
      ['Total', 1],
      ['Total', 2],
    ];
    const found = await matching(base, [
      ['Total', 1],
      ['Total', 3],
    ]);
    expect(found).toEqual({ by: 'content', uncertain: [], keyable: [], keyNotUsed: null });
  });
});

describe('a merge by a chosen key', () => {
  it('each side’s edit lands on its record when the other side sorted the rows', async () => {
    const base: Row[] = [
      HEAD,
      [101, 'Ash', 'North', 10],
      [205, 'Birch', 'South', 20],
      [312, 'Cedar', 'East', 30],
      [418, 'Dogwood', 'West', 40],
    ];
    // Main sorts by amount descending and retypes the regions; the draft edits 205's amount
    const main: Row[] = [
      HEAD,
      [418, 'Dogwood', 'W', 40],
      [312, 'Cedar', 'E', 30],
      [205, 'Birch', 'S', 20],
      [101, 'Ash', 'N', 10],
    ];
    const draft: Row[] = base.map((row) => (row[0] === 205 ? [205, 'Birch', 'South', 25] : row));
    const [b, m, d] = await Promise.all([base, main, draft].map(parse));
    const result = xlsxEngine.merge(b, m, d, {}, { rowKeys: [{ sheet: 'S1', column: 1 }] });
    expect(result.conflicts.filter((c) => c.resolution === undefined)).toEqual([]);
    const sheet = result.model.sheets[0];
    const at = (r: number, c: number) => sheet.cells[`${r}:${c}`]?.value;
    const rowOf = (id: number) => [2, 3, 4, 5].find((r) => at(r, 1) === id) as number;
    expect(at(rowOf(205), 4)).toBe(25);
    expect(at(rowOf(205), 3)).toBe('S');
    expect(at(rowOf(101), 4)).toBe(10);
  });
});

describe('a two-way comparison names records moved (movedRows)', () => {
  const base: Row[] = [
    HEAD,
    ['Ash', 'A-1', 'North', 10],
    ['Birch', 'A-2', 'South', 20],
    ['Cedar', 'A-3', 'East', 30],
    ['Dogwood', 'A-4', 'West', 40],
    ['Elm', 'A-5', 'North', 50],
  ];
  const moved = async (a: Row[], b: Row[], rowKeys: RowKey[] = []) =>
    diffWorkbooks(await parse(a), await parse(b), undefined, { rowKeys }).sheets[0];

  it('a row moved whole: moved, not edited; the rows still read as deleted and inserted', async () => {
    const next: Row[] = [HEAD, base[1], base[2], base[3], base[5], base[4]];
    const sheet = await moved(base, next);
    expect(sheet.movedRows).toEqual([{ from: 5, to: 6, edited: false, label: 'Dogwood' }]);
    expect(sheet.structural.map((one) => one.kind).toSorted()).toEqual([
      'row-deleted',
      'row-inserted',
    ]);
  });

  it('a row moved and edited names the columns that changed, by header', async () => {
    const next: Row[] = [HEAD, ['Dogwood', 'A-4', 'West', 45], base[1], base[2], base[3], base[5]];
    expect((await moved(base, next)).movedRows).toEqual([
      {
        from: 5,
        to: 2,
        edited: true,
        label: 'Dogwood',
        differing: [{ column: 4, header: 'Amount' }],
      },
    ]);
  });

  it('by a named key: every other cell changed, still the record moved; the key never differs', async () => {
    const ids: Row[] = [
      HEAD,
      [101, 'Ash', 'North', 10],
      [205, 'Birch', 'South', 20],
      [312, 'Cedar', 'East', 30],
      [418, 'Dogwood', 'West', 40],
    ];
    const next: Row[] = [HEAD, [418, 'Fir', 'Central', 41], ids[1], ids[2], ids[3]];
    const rows = (await moved(ids, next, [{ sheet: 'S1', column: 1 }])).movedRows;
    expect(rows).toEqual([
      {
        from: 5,
        to: 2,
        edited: true,
        label: 'Dogwood',
        differing: [
          { column: 2, header: 'Name' },
          { column: 3, header: 'Region' },
          { column: 4, header: 'Amount' },
        ],
      },
    ]);
    // the key alone the same, and the rest too: moved, not edited
    const same = await moved(
      ids,
      [HEAD, ids[4], ids[1], ids[2], ids[3]],
      [{ sheet: 'S1', column: 1 }],
    );
    expect(same.movedRows).toEqual([{ from: 5, to: 2, edited: false, label: 'Dogwood' }]);
  });

  it('the summary and counts say which deleted and inserted rows are records moved', async () => {
    const next: Row[] = [HEAD, ['Dogwood', 'A-4', 'West', 45], base[1], base[2], base[3], base[5]];
    const diff = diffWorkbooks(await parse(base), await parse(next));
    expect(diff.summary).toContain('1 record moved and edited');
    expect(diff.counts).toMatchObject({ rowsMoved: 1, rowsMovedEdited: 1 });
    const sorted = [HEAD, ...base.slice(1).toReversed()];
    expect(diffWorkbooks(await parse(base), await parse(sorted)).summary).toMatch(
      /\d+ records moved(?! and)/,
    );
  });

  it('nothing moved: no field', async () => {
    const next = base.map((row) => (row[0] === 'Cedar' ? ['Cedar', 'A-3', 'East', 31] : row));
    expect((await moved(base, next)).movedRows).toBeUndefined();
  });
});

describe('a column that numbers its rows is no key (the twenty-third review, must 1)', () => {
  // a ledger no other column tells apart: Main inserts a line as No. 3 and renumbers; the draft
  // writes "paid" on line 3 (Fees North 100), which is Main's No. 4
  const head: Row = ['No.', 'Item', 'Region', 'Amount', 'Note'];
  const records: Row[] = [
    ['Rent', 'North', 100],
    ['Rent', 'South', 100],
    ['Fees', 'North', 100],
    ['Fees', 'South', 200],
    ['Rent', 'North', 200],
  ];
  const numbered = (rows: Row[]): Row[] => [head, ...rows.map((row, i): Row => [i + 1, ...row])];
  const base = numbered(records);
  const main = numbered([...records.slice(0, 2), ['Rent', 'East', 300], ...records.slice(2)]);
  const draft = numbered(records.map((row, i) => (i === 2 ? [...row, 'paid'] : row)));

  it('is not offered, and chosen, is not used: numbering', async () => {
    const found = await matching(base, main, [{ sheet: 'S1', column: 1 }]);
    expect(found?.keyable.map((one) => one.column)).not.toContain(1);
    expect(found?.keyNotUsed).toEqual({ column: 1, header: 'No.', why: 'numbering' });
    expect(found?.key?.named).not.toBe(true);
  });

  it('chosen, the merge writes "paid" on Fees North 100, as with no key', async () => {
    for (const rowKeys of [[{ sheet: 'S1', column: 1 }], []]) {
      const [b, m, d] = await Promise.all([base, main, draft].map(parse));
      const result = xlsxEngine.merge(b, m, d, {}, { rowKeys });
      expect(result.conflicts.filter((c) => c.resolution === undefined)).toEqual([]);
      const sheet = result.model.sheets[0];
      const at = (r: number, c: number) => sheet.cells[`${r}:${c}`]?.value;
      const paid = [2, 3, 4, 5, 6, 7].filter((r) => at(r, 5) === 'paid');
      expect(paid.map((r) => [at(r, 2), at(r, 3), at(r, 4)])).toEqual([['Fees', 'North', 100]]);
    }
  });
});

/** A sheet of real dates (date-styled cells), a description and an amount per row. */
async function datedBook(days: string[]) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('S1');
  sheet.addRow(['Date', 'Desc', 'Amount']);
  days.forEach((day, i) => sheet.addRow([new Date(`${day}T00:00:00Z`), `d${i}`, i]));
  sheet.getColumn(1).numFmt = 'yyyy-mm-dd';
  return xlsxEngine.parse(Buffer.from(await workbook.xlsx.writeBuffer()));
}

describe('formula and date key columns (the twenty-third review, minors 7 and 10)', () => {
  it('a column of formulas is no key: formulas', async () => {
    const records: Row[] = [
      ['Ash', 'North', 10],
      ['Birch', 'South', 20],
      ['Cedar', 'East', 30],
      ['Dogwood', 'West', 40],
    ];
    const xml = (rows: Row[]) =>
      buildZip(
        workbookParts([
          worksheet(
            `<sheetData><row r="1">${['ID', 'Name', 'Region', 'Amount'].map((v, c) => cell(`${LETTERS[c]}1`, v)).join('')}</row>${rows
              .map(
                (row, i) =>
                  `<row r="${i + 2}"><c r="A${i + 2}" t="str"><f>B${i + 2}&amp;"-"&amp;C${i + 2}</f><v>${row[0]}-${row[1]}</v></c>${row
                    .map((v, c) => cell(`${LETTERS[c + 1]}${i + 2}`, v))
                    .join('')}</row>`,
              )
              .join('')}</sheetData>`,
          ),
        ]),
      );
    const [a, b] = await Promise.all(
      [records, records.toReversed()].map((rows) => xlsxEngine.parse(xml(rows))),
    );
    const found = diffWorkbooks(a, b, undefined, { rowKeys: [{ sheet: 'S1', column: 1 }] })
      .sheets[0].rowMatching;
    expect(found?.keyNotUsed).toEqual({ column: 1, header: 'ID', why: 'formulas' });
    expect(found?.keyable.map((one) => one.column)).not.toContain(1);
  });

  it('a column of dates with no time of day is offered as a number key', async () => {
    const days = ['2026-01-05', '2026-01-06', '2026-01-07', '2026-01-08', '2026-01-09'];
    const [a, b] = await Promise.all([datedBook(days), datedBook(days.toReversed())]);
    const found = diffWorkbooks(a, b).sheets[0].rowMatching;
    expect(found?.keyable).toContainEqual({ column: 1, header: 'Date', kind: 'number' });
  });
});
