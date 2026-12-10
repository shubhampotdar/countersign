// @vitest-environment jsdom
/**
 * "No changes" is said only when the comparison lists nothing at all: no cell, row, column,
 * paragraph or item, and nothing in `alsoDifferent` (what the engine sees differ but lists no
 * item for, such as column widths, or a paragraph only reformatted). The counts alone never
 * decide it: a table added, an empty column inserted, or widths changed with every count at 0 is
 * still a change, shown and never called "no changes".
 */
import { render, screen } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import type { DocDiff, DocModel, WorkbookDiff, WorkbookModel } from '../../src/shared/api/engine';
import { DocDiffView } from '../../src/web/components/doc-diff/DocDiffView';
import { XlsxDiffView } from '../../src/web/components/xlsx-diff/XlsxDiffView';
import { navPosText } from '../../src/web/components/xlsx-diff/items';
import {
  changedWords,
  changeTitle,
  typeBadge,
  navPosText as docNavPosText,
} from '../../src/web/components/doc-diff/items';
import { changeCount } from '../../src/web/pages/change-request/counts';

const COUNTS = {
  input: 0,
  formula: 0,
  recalc: 0,
  format: 0,
  hardcoded: 0,
  rowsInserted: 0,
  rowsDeleted: 0,
  colsInserted: 0,
  colsDeleted: 0,
  sheetsAdded: 0,
  sheetsRemoved: 0,
  sheetsRenamed: 0,
  sheetsChanged: 0,
};
const NO_SHEETS: WorkbookModel = { sheets: [] };
const TABLE = {
  kind: 'table' as const,
  key: 'table:Sales',
  label: 'Sales',
  change: 'added' as const,
  before: null,
  after: 'named Sales; covers A1:C12 on Data; columns Name and Amt; a header row and no totals row',
  sheet: 'Data',
  address: 'A1:C12',
};
const WIDTHS = 'column widths on Data';
const said = (): string => document.body.textContent ?? '';

describe('a workbook', () => {
  it('shows a table added, under Tables, and says nothing of "no changes"', () => {
    const diff: WorkbookDiff = {
      sheets: [],
      counts: COUNTS,
      summary: '1 table added',
      tables: [TABLE],
    };
    render(<XlsxDiffView diff={diff} before={NO_SHEETS} after={NO_SHEETS} />);
    expect(screen.getByRole('heading', { name: 'Tables (1)' })).toBeTruthy();
    expect(said()).toContain('covers A1:C12 on Data');
    expect(said().toLowerCase()).not.toContain('no changes');
  });

  it('shows what is also different, and says nothing of "no changes"', () => {
    const diff: WorkbookDiff = {
      sheets: [],
      counts: COUNTS,
      summary: `also different: ${WIDTHS}`,
      alsoDifferent: [WIDTHS],
    };
    render(<XlsxDiffView diff={diff} before={NO_SHEETS} after={NO_SHEETS} />);
    expect(screen.getByTestId('also-different').textContent).toContain(WIDTHS);
    expect(said().toLowerCase()).not.toContain('no changes');
  });

  it('steps through nothing without calling it "no changes" while anything else is listed', () => {
    expect(navPosText(-1, 0, true)).toBe('nothing to step through');
    expect(navPosText(-1, 0, false)).toBe('no changes');
    expect(docNavPosText(-1, 0, true)).toBe('nothing to step through');
    expect(docNavPosText(-1, 0, false)).toBe('no changes');
  });
});

describe('a document', () => {
  const COUNTS_DOC = {
    modified: 0,
    inserted: 0,
    deleted: 0,
    moved: 0,
    wordsAdded: 0,
    wordsRemoved: 0,
  };
  const EMPTY: DocModel = { blocks: [] };

  it('shows what is also different, and says nothing of "no changes"', () => {
    const diff: DocDiff = {
      blocks: [],
      counts: COUNTS_DOC,
      summary: 'also different: 2 tracked changes it arrived with',
      alsoDifferent: ['2 tracked changes it arrived with'],
    };
    render(<DocDiffView diff={diff} before={EMPTY} after={EMPTY} />);
    expect(screen.getByTestId('also-different').textContent).toContain('2 tracked changes');
    expect(said().toLowerCase()).not.toContain('no changes');
  });
});

it('names a paragraph only reformatted as such, not as wording changed', () => {
  const block = {
    status: 'modified' as const,
    oldIndex: 0,
    newIndex: 0,
    formatChanged: true as const,
    segments: [{ op: 'eq' as const, text: 'Clause 4. Rent.' }],
  } as unknown as DocDiff['blocks'][number];
  expect(changeTitle(block)).toBe('Formatting changed');
  expect(typeBadge(block).label).toBe('Formatting changed');
  expect(changedWords(block)).toBe('Formatting only: the wording is the same');
});

describe('the number on the Changes tab', () => {
  it('is the count when the comparison agrees with it', () => {
    expect(changeCount({ ...COUNTS, input: 2, changes: 2 }, '2 inputs changed')).toBe(2);
    expect(changeCount({ ...COUNTS, changes: 0 }, 'No changes')).toBe(0);
  });

  it('is what the comparison lists: a table and column widths with every other count at 0', () => {
    // the server counts every entry the engine's comparison lists (items and alsoDifferent too)
    expect(changeCount({ ...COUNTS, changes: 2 }, `1 table added; also different: ${WIDTHS}`)).toBe(
      2,
    );
  });

  it('is never 0 beside a comparison that lists something (a guard: the server says so too)', () => {
    expect(changeCount({ ...COUNTS, changes: 0 }, `also different: ${WIDTHS}`)).toBeNull();
  });
});
