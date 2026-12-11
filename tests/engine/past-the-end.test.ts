/**
 * Past the end of the data an empty line is not a line (the tenth review,
 * must 5). One row typed at row 7 of a four-row sheet read "3 rows inserted
 * (5–7)"; cells typed in F1 and G2 of a two-column sheet read "5 columns
 * inserted C–G". A line that holds something past the old end was added at
 * the end, and is listed as such (`atEnd`, counted in rowsAdded and
 * colsAdded); the empty lines before it are not listed. Inside the data an
 * inserted empty line still counts: it moves what comes after it (the ninth
 * review, item 12).
 *
 * Generated: a sheet of labelled records; on the later version, cells typed
 * at random places past the end, by rows and by columns, with gaps of empty
 * lines of random size, alone and with a real row or column inserted inside
 * the data (empty or not). The comparison lists exactly the lines that hold
 * something past the end and exactly the lines inserted inside, and every
 * count equals what is listed.
 */
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { colToLetters } from '../../src/engine/xlsx/a1';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import type { SheetDiff, WorkbookDiff } from '../../src/engine/xlsx/diff';
import { workbookCountFaults } from './builders/comparison';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Cells = Map<string, string | number>;

/** A one-sheet workbook of these cells, keyed `r:c`. */
function book(cells: Cells): Buffer {
  const rows = new Map<number, Array<[number, string | number]>>();
  for (const [key, value] of cells) {
    const [r, c] = key.split(':').map(Number);
    const row = rows.get(r) ?? [];
    row.push([c, value]);
    rows.set(r, row);
  }
  const xml = [...rows.entries()]
    .toSorted(([x], [y]) => x - y)
    .map(
      ([r, row]) =>
        `<row r="${r}">${row
          .toSorted(([x], [y]) => x - y)
          .map(([c, value]) =>
            typeof value === 'number'
              ? `<c r="${colToLetters(c)}${r}"><v>${value}</v></c>`
              : `<c r="${colToLetters(c)}${r}" t="inlineStr"><is><t>${value}</t></is></c>`,
          )
          .join('')}</row>`,
    )
    .join('');
  return buildZip(workbookParts([worksheet(`<sheetData>${xml}</sheetData>`)]));
}

/** Records: row r has its label in A and distinct numbers across. */
function records(rows: number, cols: number): Cells {
  const cells: Cells = new Map();
  for (let r = 1; r <= rows; r++) {
    cells.set(`${r}:1`, `rec${r}`);
    for (let c = 2; c <= cols; c++) cells.set(`${r}:${c}`, r * 100 + c);
  }
  return cells;
}

async function compare(before: Cells, after: Cells): Promise<WorkbookDiff> {
  const [a, b] = await Promise.all([book(before), book(after)].map((f) => xlsxEngine.parse(f)));
  const diff = xlsxEngine.diff(a, b);
  expect(workbookCountFaults(diff)).toEqual([]);
  return diff;
}

const lines = (sheet: SheetDiff, kind: string, atEnd: boolean): number[] =>
  sheet.structural
    .filter((s) => s.kind === kind && Boolean(s.atEnd) === atEnd)
    .map((s) => s.index)
    .toSorted((x, y) => x - y);

describe('past the end of the data an empty line is not a line', () => {
  it('the reviewer’s case: a row typed at row 7 of four, a note in C2', async () => {
    const before = records(4, 2);
    const after = new Map(before);
    after.set('7:1', 'rec7');
    after.set('7:2', 707);
    after.set('2:3', 'a note');
    const diff = await compare(before, after);
    const [sheet] = diff.sheets;
    expect(sheet.structural).toEqual([
      { kind: 'row-inserted', index: 7, atEnd: true, label: 'rec7' },
      { kind: 'col-inserted', index: 3, atEnd: true },
    ]);
    expect(diff.counts).toMatchObject({
      rowsInserted: 0,
      rowsAdded: 1,
      colsInserted: 0,
      colsAdded: 1,
      input: 0,
    });
    expect(diff.summary).toBe('1 row added at the end, 1 column added at the end');
    // the empty rows 5 and 6 are where they were
    expect(sheet.rows.filter((entry) => entry.status !== 'same')).toEqual([
      { old: null, new: 7, status: 'inserted', atEnd: true },
    ]);
  });

  it('the reviewer’s case: cells typed in F1 and G2 of a two-column sheet', async () => {
    const before = records(4, 2);
    const after = new Map(before);
    after.set('1:6', 'x');
    after.set('2:7', 5);
    const diff = await compare(before, after);
    const [sheet] = diff.sheets;
    expect(lines(sheet, 'col-inserted', true)).toEqual([6, 7]);
    expect(lines(sheet, 'col-inserted', false)).toEqual([]);
    expect(diff.counts).toMatchObject({ colsInserted: 0, colsAdded: 2, input: 0 });
    expect(diff.summary).toBe('2 columns added at the end');
  });

  it('a line cleared at the end is deleted; the empty ones before it are not', async () => {
    const before = records(4, 2);
    before.set('7:1', 'rec7');
    const diff = await compare(before, records(4, 2));
    expect(diff.sheets[0].structural).toEqual([{ kind: 'row-deleted', index: 7, label: 'rec7' }]);
    expect(diff.summary).toBe('1 row deleted');
  });

  it('generated: exactly the lines that hold something past the end, and those inserted inside', async () => {
    const insert = fc.option(
      fc.record({
        axis: fc.constantFrom('row' as const, 'col' as const),
        at: fc.integer({ min: 2, max: 6 }),
        empty: fc.boolean(),
      }),
    );
    // cells typed past the end of the rows (any column, some past the end of the columns too)
    // and past the end of the columns (any row): distances with gaps
    const typed = fc.array(
      fc.record({
        past: fc.constantFrom('row' as const, 'col' as const, 'both' as const),
        distance: fc.integer({ min: 1, max: 6 }),
        along: fc.integer({ min: 1, max: 9 }),
      }),
      { maxLength: 5 },
    );
    await fc.assert(
      fc.asyncProperty(
        fc.integer({ min: 3, max: 6 }),
        fc.integer({ min: 3, max: 5 }),
        insert,
        typed,
        async (rowCount, colCount, inserted, cells) => {
          const before = records(rowCount, colCount);
          // the later version's records, with one line inserted inside the data
          let after: Cells = new Map(before);
          let rowEnd = rowCount;
          let colEnd = colCount;
          const inside = { rows: [] as number[], cols: [] as number[] };
          if (inserted && inserted.at <= (inserted.axis === 'row' ? rowCount : colCount)) {
            const { axis, at, empty } = inserted;
            const moved: Cells = new Map();
            for (const [key, value] of after) {
              const [r, c] = key.split(':').map(Number);
              if (axis === 'row') moved.set(`${r >= at ? r + 1 : r}:${c}`, value);
              else moved.set(`${r}:${c >= at ? c + 1 : c}`, value);
            }
            if (!empty) {
              if (axis === 'row') {
                moved.set(`${at}:1`, 'inserted');
                for (let c = 2; c <= colCount; c++) moved.set(`${at}:${c}`, 9000 + c);
              } else for (let r = 1; r <= rowCount; r++) moved.set(`${r}:${at}`, 7000 + r);
            }
            after = moved;
            if (axis === 'row') {
              rowEnd++;
              inside.rows.push(at);
            } else {
              colEnd++;
              inside.cols.push(at);
            }
          }
          for (const { past, distance, along } of cells) {
            const r = past === 'col' ? Math.min(along, rowEnd) : rowEnd + distance;
            const c = past === 'row' ? Math.min(along, colEnd) : colEnd + distance;
            after.set(`${r}:${c}`, `typed ${r},${c}`);
          }
          const holding = (axis: 0 | 1, end: number): number[] =>
            [
              ...new Set(
                [...after.keys()]
                  .map((key) => Number(key.split(':')[axis]))
                  .filter((line) => line > end),
              ),
            ].toSorted((x, y) => x - y);
          const diff = await compare(before, after);
          const [sheet] = diff.sheets;
          const what = JSON.stringify({ rowCount, colCount, inserted, cells });
          expect(lines(sheet, 'row-inserted', false), what).toEqual(inside.rows);
          expect(lines(sheet, 'col-inserted', false), what).toEqual(inside.cols);
          expect(lines(sheet, 'row-inserted', true), what).toEqual(holding(0, rowEnd));
          expect(lines(sheet, 'col-inserted', true), what).toEqual(holding(1, colEnd));
          expect(lines(sheet, 'row-deleted', false), what).toEqual([]);
          expect(lines(sheet, 'col-deleted', false), what).toEqual([]);
          expect(diff.counts, what).toMatchObject({
            rowsInserted: inside.rows.length,
            colsInserted: inside.cols.length,
            rowsAdded: holding(0, rowEnd).length,
            colsAdded: holding(1, colEnd).length,
            input: 0,
            formula: 0,
          });
          // and the same both ways: deleted, never "removed" past the end of the later version
          const back = await compare(after, before);
          expect(
            back.sheets[0].structural.filter((s) => s.kind.endsWith('inserted')),
            what,
          ).toEqual([]);
        },
      ),
      { numRuns: 120 },
    );
  });
});
