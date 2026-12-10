// @vitest-environment jsdom
/**
 * Kinds of change beyond cells and paragraphs (defined names, notes, validation, headers,
 * footnotes …): each kind its own section with a count, each item a row with where it is and
 * before and after, the words that changed marked.
 */
import { fireEvent, render, screen, within } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import type { DocDiff, DocModel, WorkbookDiff, WorkbookModel } from '../../src/shared/api/engine';
import { DocDiffView } from '../../src/web/components/doc-diff/DocDiffView';
import { ItemSections } from '../../src/web/components/item-changes/ItemSections';
import { workbookItemSections } from '../../src/web/components/item-changes/item-kinds';
import { wordDiff } from '../../src/web/components/item-changes/words';
import { XlsxDiffView } from '../../src/web/components/xlsx-diff/XlsxDiffView';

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
const WORKBOOK: WorkbookDiff = {
  sheets: [],
  counts: COUNTS,
  summary: '',
  definedNames: [
    {
      kind: 'definedName',
      key: 'name::TaxRate',
      label: 'TaxRate',
      change: 'changed',
      before: '=Inputs!$B$4',
      after: '=Inputs!$B$5',
    },
    {
      kind: 'definedName',
      key: 'name::ExitCap',
      label: 'ExitCap',
      change: 'added',
      before: null,
      after: '0.0625',
    },
  ],
  cellNotes: [
    {
      kind: 'cellNote',
      key: 'note:Inputs:B4',
      label: 'Inputs!B4',
      change: 'changed',
      before: 'Rate agreed with the lender in March',
      after: 'Rate agreed with the lender in June',
      sheet: 'Inputs',
      address: 'B4',
    },
  ],
  dataValidations: [],
};
const NO_SHEETS: WorkbookModel = { sheets: [] };

describe('wordDiff', () => {
  it('marks the words removed and added, keeping the rest', () => {
    expect(wordDiff('agreed in March 2026', 'agreed in June 2026')).toEqual({
      before: [
        { text: 'agreed in ', changed: false },
        { text: 'March', changed: true },
        { text: ' 2026', changed: false },
      ],
      after: [
        { text: 'agreed in ', changed: false },
        { text: 'June', changed: true },
        { text: ' 2026', changed: false },
      ],
    });
  });
});

describe('item changes in a workbook diff', () => {
  it('gives each kind its own section with a count, and skips empty lists', () => {
    render(<XlsxDiffView diff={WORKBOOK} before={NO_SHEETS} after={NO_SHEETS} />);
    expect(screen.getByRole('heading', { name: 'Defined names (2)' })).toBeTruthy();
    expect(screen.getByRole('heading', { name: 'Cell notes (1)' })).toBeTruthy();
    expect(screen.queryByRole('heading', { name: /Data validation/ })).toBeNull();
    // never the engine's raw names for the kind, or the item's key
    expect(document.body.textContent).not.toMatch(/definedName|cellNote|name::/);
  });

  it('shows a row with its place, its change, and the changed words marked', () => {
    render(<XlsxDiffView diff={WORKBOOK} before={NO_SHEETS} after={NO_SHEETS} />);
    const row = screen
      .getAllByTestId('item-change')
      .find((r) => r.textContent?.includes('Inputs!B4'));
    if (!row) throw new Error('no row for the note');
    expect(row.querySelector('del')?.textContent).toBe('March');
    expect(row.querySelector('ins')?.textContent).toBe('June');
    const added = screen
      .getAllByTestId('item-change')
      .find((r) => r.textContent?.includes('ExitCap'));
    expect(added?.textContent).toContain('Added');
  });

  it('reads a list the engine did not send as empty', () => {
    const bare = { sheets: [], counts: COUNTS, summary: '' } as WorkbookDiff;
    render(<XlsxDiffView diff={bare} before={NO_SHEETS} after={NO_SHEETS} />);
    expect(screen.queryByTestId('item-sections')).toBeNull();
  });
});

it('offers the way to a cell where the view can show it', () => {
  const shown: string[] = [];
  const notes = workbookItemSections(WORKBOOK).filter((s) => s.kind === 'cellNote');
  render(<ItemSections sections={notes} onPlace={(item) => shown.push(item.key)} />);
  fireEvent.click(screen.getByRole('button', { name: 'Show Inputs!B4' }));
  expect(shown).toEqual(['note:Inputs:B4']);
});

describe('item changes in a document diff', () => {
  const DOC: DocDiff = {
    blocks: [],
    counts: { modified: 0, inserted: 0, deleted: 0, moved: 0, wordsAdded: 0, wordsRemoved: 0 },
    summary: '',
    headersFooters: [
      {
        kind: 'footer',
        key: 'footer:1:default',
        label: 'Footer, section 1',
        change: 'changed',
        before: 'Draft for discussion',
        after: 'Final',
      },
    ],
    notes: [
      {
        kind: 'footnote',
        key: 'footnote:3',
        label: 'Footnote 3',
        change: 'removed',
        before: 'Subject to the lender’s consent.',
        after: null,
        block: 0,
      },
    ],
  };
  const EMPTY: DocModel = { blocks: [] };

  it('lists footers and footnotes in their own sections', () => {
    render(<DocDiffView diff={DOC} before={EMPTY} after={EMPTY} />);
    expect(screen.getByRole('heading', { name: 'Footers (1)' })).toBeTruthy();
    expect(screen.getByRole('heading', { name: 'Footnotes (1)' })).toBeTruthy();
    const removed = screen.getAllByTestId('item-change')[1];
    expect(removed.textContent).toContain('Removed');
    fireEvent.click(within(removed).getByRole('button', { name: 'Show the paragraph' }));
  });
});
