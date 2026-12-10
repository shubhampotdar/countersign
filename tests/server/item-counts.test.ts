/**
 * Changes to defined names, notes, rules, sheet order and visibility, headers,
 * footers and notes count wherever a list says "N changes"; a diff saved
 * before a list existed lacks it, and it counts as empty.
 */
import { expect, it } from 'vitest';
import type { AnyDiff } from '../../src/engine';
import { countsOf, itemChanges } from '../../src/server/work/tasks/comparing';

const BOOK_COUNTS = {
  input: 1,
  formula: 0,
  recalc: 4,
  format: 0,
  rowsInserted: 0,
  rowsDeleted: 0,
  colsInserted: 0,
  colsDeleted: 0,
  sheetsAdded: 0,
  sheetsRemoved: 0,
  sheetsRenamed: 0,
  sheetsChanged: 1,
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
  expect(countsOf(old)).toMatchObject({ items: 0, changes: 1 });
});

it('counts item changes, workbook and document', () => {
  const book = {
    sheets: [],
    counts: BOOK_COUNTS,
    summary: '',
    definedNames: [name('Rate'), name('Tax')],
    sheetOrder: [{ ...name('sheetOrder'), kind: 'sheetOrder' }],
  } as unknown as AnyDiff;
  expect(countsOf(book)).toMatchObject({ items: 3, changes: 4, recalc: 4 });
  const doc = {
    blocks: [],
    counts: { modified: 1, inserted: 0, deleted: 0, moved: 0, wordsAdded: 2, wordsRemoved: 1 },
    summary: '',
    headersFooters: [{ ...name('header:1:first'), kind: 'header' }],
  } as unknown as AnyDiff;
  expect(countsOf(doc)).toMatchObject({ items: 1, changes: 2 });
  expect(itemChanges(doc).map((i) => i.kind)).toEqual(['header']);
});
