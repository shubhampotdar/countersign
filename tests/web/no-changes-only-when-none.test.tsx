// @vitest-environment jsdom
/**
 * "No changes" is said only when the comparison lists nothing at all: no cell, row, column,
 * paragraph or item, and nothing in `alsoDifferent` (what the engine sees differ but lists no
 * item for, such as column widths, or a paragraph only reformatted). The counts alone never
 * decide it: a table added, an empty column inserted, or widths changed with every count at 0 is
 * still a change, shown and never called "no changes". And every number shown is the engine's count,
 * as it is (below).
 */
import { cleanup, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { ChangeRequestPageData, MergePreview } from '../../src/shared/api/change-requests';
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
import { kindChips } from '../../src/shared/kinds';
import { ChangeGroup } from '../../src/web/components/xlsx-diff/ChangeList';
import { changeItems } from '../../src/web/components/xlsx-diff/items';
import { SheetTabs } from '../../src/web/components/xlsx-diff/SheetChrome';
import { changeCount } from '../../src/web/pages/change-request/counts';
import { SummaryCard } from '../../src/web/pages/change-request/SummaryCard';
import { combinedText } from '../../src/web/pages/merge/decisions';
import { CR_5 } from './fixtures/typed';
import { NO_WORKBOOK_COUNTS, NO_DOC_COUNTS } from './fixtures/counts';

const COUNTS = NO_WORKBOOK_COUNTS;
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
  const COUNTS_DOC = NO_DOC_COUNTS;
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

/** A change request's page whose comparison has these counts. */
const page = (counts: ChangeRequestPageData['counts']): ChangeRequestPageData => ({
  ...CR_5,
  summary: '17 changes',
  counts,
});
const card = (counts: ChangeRequestPageData['counts']): string => {
  render(
    <MemoryRouter>
      <SummaryCard data={page(counts)} />
    </MemoryRouter>,
  );
  return screen.getByTestId('summary-card').textContent ?? '';
};
const without = <T extends object>(counts: T, ...keys: string[]): T =>
  Object.fromEntries(Object.entries(counts).filter(([key]) => !keys.includes(key))) as T;

/*
 * Each number a page shows about a comparison is the engine's field, shown as it is. The fields
 * below are set so that no sum of the others gives them (formulaOnly is not formula − hardcoded,
 * edits is not the cell counts added up, the recalculated runs add up to less than recalc): a page
 * that worked a number out would show something else. A field the answer does not carry reads
 * "not known", never 0.
 */
describe('each number shown is the engine’s field', () => {
  const FIELDS = {
    ...COUNTS,
    input: 2,
    formula: 3,
    hardcoded: 1,
    recalc: 9,
    rowsInserted: 1,
    colsInserted: 1,
    rowsDeleted: 1,
    formulaOnly: 5,
    rowsAdded: 2,
    colsAdded: 0,
    linesInserted: 4,
    linesDeleted: 6,
    edits: 11,
    items: 1,
    alsoDifferent: 0,
    changes: 17,
  };
  const RECALC_RUN = {
    type: 'recalc' as const,
    r1: 3,
    c1: 2,
    r2: 4,
    c2: 2,
    range: 'B3:B4',
    count: 2,
    first: 0,
  };
  const SHEET: WorkbookDiff['sheets'][number] = {
    status: 'modified',
    oldName: 'Model',
    newName: 'Model',
    rows: [],
    cols: [],
    changes: [],
    runs: [RECALC_RUN],
    structural: [],
    counts: FIELDS,
  };
  it('the Changes tab shows `changes`', () => {
    expect(changeCount(FIELDS, '17 changes')).toBe(17);
    expect(changeCount(without(FIELDS, 'changes'), '17 changes')).toBeNull();
  });

  it('the chips show formulaOnly, rowsAdded and every other kind as counted', () => {
    const chips = kindChips('xlsx', FIELDS).map((chip) => chip.text);
    expect(chips).toContain('5 formulas changed');
    expect(chips).toContain('1 formula typed over');
    expect(chips).toContain('2 rows added at the end');
    expect(chips).toContain('1 row inserted');
    expect(chips).toContain('1 other item changed');
    expect(chips).not.toContain('columns added at the end: not known');
  });

  it('a chip whose count is missing says not known', () => {
    const chips = kindChips('xlsx', without(FIELDS, 'formulaOnly', 'items')).map((c) => c.text);
    expect(chips).toContain('formulas changed: not known');
    expect(chips).toContain('other items changed: not known');
    expect(chips.join(' ')).not.toMatch(/\b2 formulas changed/);
  });

  it('the summary card shows linesInserted and linesDeleted', () => {
    const text = card(FIELDS);
    expect(text).toContain('+4 / −6');
    expect(text).not.toContain('+2');
  });

  it('the summary card says not known for a count it does not have', () => {
    expect(card(without(FIELDS, 'linesInserted'))).toContain('not known');
  });

  it('the document card shows the engine’s words and paragraphs, or not known', () => {
    const doc = {
      ...NO_DOC_COUNTS,
      modified: 3,
      inserted: 1,
      deleted: 2,
      wordsAdded: 30,
      wordsRemoved: 12,
    };
    expect(card(doc)).toContain('+30 / −12');
    cleanup();
    expect(card(without(doc, 'wordsRemoved'))).toContain('not known');
  });

  it('a sheet tab shows its `edits`, or a question mark said as not known', () => {
    render(<SheetTabs sheets={[SHEET]} shown={0} onShow={() => undefined} />);
    expect(screen.getByTestId('sheet-tab-Model').textContent).toBe('Model11');
    cleanup();
    const unknown = { ...SHEET, counts: without(FIELDS, 'edits') };
    render(<SheetTabs sheets={[unknown]} shown={0} onShow={() => undefined} />);
    expect(screen.getByTestId('sheet-tab-Model').textContent).toContain(
      'Number of changes not known',
    );
  });

  it('the recalculated toggle shows the sheet’s `recalc`, not its runs added up', () => {
    const diff: WorkbookDiff = { sheets: [SHEET], counts: FIELDS, summary: '17 changes' };
    render(
      <ChangeGroup
        sheet={SHEET}
        items={changeItems(diff)}
        active={new Set()}
        current={null}
        recalcOpen={false}
        onToggleRecalc={() => undefined}
        onOpen={() => undefined}
      />,
    );
    expect(screen.getByTestId('recalc-toggle').textContent).toContain('9 recalculated cells');
  });

  it('the merge page shows the preview’s counts, or says one is not known', () => {
    const xlsx = { fromMain: 12, fromBranch: 3, both: 0, rowsInserted: 2, rowsDeleted: 0 };
    expect(combinedText(xlsx, false)).toBe(
      ' (12 cells from Main, 3 cells from the draft, 2 rows inserted)',
    );
    // rows deleted are said as rows inserted are (nineteenth look, minor)
    expect(combinedText({ ...xlsx, rowsDeleted: 3 }, false)).toBe(
      ' (12 cells from Main, 3 cells from the draft, 2 rows inserted, 3 rows deleted)',
    );
    expect(combinedText({ ...xlsx, rowsInserted: 0, rowsDeleted: 1 }, false)).toBe(
      ' (12 cells from Main, 3 cells from the draft, 1 row deleted)',
    );
    // an answer without a count the contract requires: said not known, never 0
    const partial = { fromBranch: 3 } as unknown as MergePreview['stats'];
    expect(combinedText(partial, true)).toContain('paragraphs (how many not known)');
    // paragraphs both sides changed, combined: counted, never "0 and 0" (fifteenth look, should 3)
    const doc = { fromMain: 0, fromBranch: 0, both: 7, inserted: 0, deleted: 0 };
    expect(combinedText(doc, true)).toBe(
      ' (0 paragraphs from Main, 0 paragraphs from the draft, 7 paragraphs both changed)',
    );
    // Main has not moved: no merge ran, so nothing is said
    expect(combinedText(null, false)).toBe('');
  });
});
