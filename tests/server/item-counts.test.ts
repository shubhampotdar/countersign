/**
 * Changes to defined names, notes, rules, sheet order and visibility, tables,
 * headers, footers and notes are listed as items; a diff saved before a list
 * existed lacks it, and it counts as empty. Every number of a comparison is
 * the engine's own (`counts.items` and `counts.changes` among them), passed on
 * as it is and never counted here (change-count.test.ts holds each to the
 * engine's for real pairs).
 */
import { expect, it } from 'vitest';
import type { AnyDiff } from '../../src/engine';
import { countsOf, itemChanges } from '../../src/server/work/tasks/comparing';

const BOOK_COUNTS = {
  input: 1,
  formula: 0,
  recalc: 4,
  format: 0,
  hardcoded: 0,
  rowsInserted: 0,
  rowsDeleted: 0,
  colsInserted: 0,
  colsDeleted: 0,
  rowsAdded: 0,
  colsAdded: 0,
  formulaOnly: 0,
  linesInserted: 0,
  linesDeleted: 0,
  edits: 1,
  sheetsAdded: 0,
  sheetsRemoved: 0,
  sheetsRenamed: 0,
  sheetsChanged: 1,
  items: 3,
  alsoDifferent: 0,
  changes: 8,
};
const DOC_COUNTS = {
  modified: 1,
  inserted: 0,
  deleted: 0,
  moved: 0,
  wordsAdded: 2,
  wordsRemoved: 1,
  items: 1,
  alsoDifferent: 0,
  changes: 2,
};
const name = (key: string) => ({
  kind: 'definedName',
  key,
  label: key,
  change: 'changed',
  before: '1',
  after: '2',
});

it('takes a missing item list as empty', () => {
  const old = { sheets: [], counts: BOOK_COUNTS, summary: '1 input changed' } as unknown as AnyDiff;
  expect(itemChanges(old)).toEqual([]);
});

it('refuses a comparison that left a count out, rather than counting it itself', () => {
  for (const missing of ['changes', 'items', 'edits', 'rowsAdded'] as const) {
    const { [missing]: _, ...uncounted } = BOOK_COUNTS;
    const old = { sheets: [], counts: uncounted, summary: '' } as unknown as AnyDiff;
    expect(() => countsOf(old), missing).toThrow(`did not give counts.${missing}`);
  }
  const { alsoDifferent: _, ...uncounted } = DOC_COUNTS;
  const doc = { blocks: [], counts: uncounted, summary: '' } as unknown as AnyDiff;
  expect(() => countsOf(doc)).toThrow('did not give counts.alsoDifferent');
});

it('refuses a comparison with a sheet whose counts left one out', () => {
  const { linesInserted: _, ...uncounted } = BOOK_COUNTS;
  const sheet = { counts: uncounted };
  const book = { sheets: [sheet], counts: BOOK_COUNTS, summary: '' } as unknown as AnyDiff;
  expect(() => countsOf(book)).toThrow('did not give sheets.0.counts.linesInserted');
});

it("passes the engine's counts on as they are, workbook and document", () => {
  const book = {
    sheets: [],
    counts: BOOK_COUNTS,
    summary: '',
    definedNames: [name('Rate'), name('Tax')],
    sheetOrder: [{ ...name('sheetOrder'), kind: 'sheetOrder' }],
  } as unknown as AnyDiff;
  expect(countsOf(book)).toBe(BOOK_COUNTS);
  expect(itemChanges(book)).toHaveLength(3);
  const doc = {
    blocks: [],
    counts: DOC_COUNTS,
    summary: '',
    headersFooters: [{ ...name('header:1:first'), kind: 'header' }],
  } as unknown as AnyDiff;
  expect(countsOf(doc)).toBe(DOC_COUNTS);
  expect(itemChanges(doc).map((i) => i.kind)).toEqual(['header']);
});
