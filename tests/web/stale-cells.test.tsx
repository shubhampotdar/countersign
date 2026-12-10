// @vitest-environment jsdom
/**
 * Formulas the engine could not recalculate keep the value Excel stored, which a change may have
 * made out of date: the grid marks them, with the reason on hover and for a screen reader, and a
 * workbook diff lists them under their own heading.
 */
import { fireEvent, render, screen, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { WorkbookDiff, WorkbookModel } from '../../src/shared/api/engine';
import { WorkbookPreview } from '../../src/web/components/version-preview/WorkbookPreview';
import { CellInspector } from '../../src/web/components/xlsx-diff/CellInspector';
import { XlsxDiffView } from '../../src/web/components/xlsx-diff/XlsxDiffView';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import { drawnCell, layOutGrids } from './grid-layout';

layOutGrids({ viewPx: 400, rows: 15 });

const MODEL: WorkbookModel = {
  sheets: [
    {
      name: 'Inputs',
      rowCount: 10,
      colCount: 4,
      cells: {
        '1:1': { r: 1, c: 1, value: 5, text: '5' },
        '2:2': { r: 2, c: 2, value: 7, text: '7', formula: 'LAMBDA(x,x)(7)', stale: true },
      },
    },
  ],
};

describe('a stale cell in the grid', () => {
  it('is marked, and says why on hover and to a screen reader', () => {
    fakeApi({});
    render(
      <MemoryRouter>
        <ToastProvider>
          <WorkbookPreview model={MODEL} versionId={1} fileId={1} blame={false} />
        </ToastProvider>
      </MemoryRouter>,
    );
    const stale = drawnCell(2, 2);
    expect(stale.classList.contains('stale')).toBe(true);
    expect(stale.title).toMatch(/^Not recalculated/);
    expect(stale.querySelector('.sr-only')?.textContent).toMatch(/not recalculated/i);
    expect(drawnCell(1, 1).classList.contains('stale')).toBe(false);
  });
});

describe('a diff’s cells that were not recalculated', () => {
  const COUNTS = {
    input: 1,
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
  const DIFF: WorkbookDiff = {
    sheets: [],
    counts: COUNTS,
    summary: '',
    notRecalculated: ['Inputs!B2', "'Rent Roll'!C4"],
  };

  it('have their own heading, with each cell named', () => {
    const empty: WorkbookModel = { sheets: [] };
    render(<XlsxDiffView diff={DIFF} before={empty} after={empty} />);
    const section = screen.getByRole('region', { name: 'Not recalculated (2)' });
    expect(within(section).getByText('Inputs!B2')).toBeTruthy();
    expect(within(section).getByText("'Rent Roll'!C4")).toBeTruthy();
  });

  it('nothing when every formula was recalculated', () => {
    const empty: WorkbookModel = { sheets: [] };
    render(<XlsxDiffView diff={{ ...DIFF, notRecalculated: [] }} before={empty} after={empty} />);
    expect(screen.queryByRole('region', { name: /Not recalculated/ })).toBeNull();
    fireEvent.keyDown(document.body, { key: 'j' });
  });

  it('leave Cmd+P, Ctrl+P and other keys held with a modifier to the browser (review of B4)', () => {
    const empty: WorkbookModel = { sheets: [] };
    render(<XlsxDiffView diff={DIFF} before={empty} after={empty} />);
    // fireEvent answers false when the page prevented what the browser would do
    expect(fireEvent.keyDown(document.body, { key: 'p', metaKey: true })).toBe(true);
    expect(fireEvent.keyDown(document.body, { key: 'p', ctrlKey: true })).toBe(true);
    expect(fireEvent.keyDown(document.body, { key: 'n', altKey: true })).toBe(true);
    expect(fireEvent.keyDown(document.body, { key: 'n' })).toBe(false);
  });
});

/** A row or column that is where it was. */
const SAME = (n: number): { old: number; new: number; status: 'same' } => ({
  old: n,
  new: n,
  status: 'same',
});

describe('a stale cell in the cell details', () => {
  const SHEET = {
    status: 'unchanged' as const,
    oldName: 'Inputs',
    newName: 'Inputs',
    rows: [SAME(1), SAME(2)],
    cols: [SAME(1), SAME(2)],
    changes: [],
    runs: [],
    structural: [],
    counts: {
      input: 0,
      formula: 0,
      recalc: 0,
      format: 0,
      hardcoded: 0,
      rowsInserted: 0,
      rowsDeleted: 0,
      colsInserted: 0,
      colsDeleted: 0,
    },
  };

  it('says the value was not recalculated, not only that it is unchanged', () => {
    render(
      <MemoryRouter>
        <ToastProvider>
          <CellInspector
            sheet={SHEET}
            selected={{ r: 2, c: 2, side: 'new' }}
            beforeSheet={MODEL.sheets[0]}
            afterSheet={MODEL.sheets[0]}
            change={undefined}
            run={null}
            trace={null}
            onDriver={() => undefined}
            threads={[]}
          />
        </ToastProvider>
      </MemoryRouter>,
    );
    const inspector = screen.getByTestId('inspector');
    expect(within(inspector).getByText('Not recalculated')).toBeTruthy();
    expect(within(inspector).queryByText('Unchanged')).toBeNull();
    expect(within(inspector).getByTestId('stale-note').textContent).toContain(
      'value Excel last stored',
    );
  });
});
