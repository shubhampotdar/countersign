// @vitest-environment jsdom
/**
 * Find in this sheet (fifteenth web look): a sheet wider than WINDOW_COLUMNS_FROM draws only the
 * columns in view, so the browser's own find missed the rest. Ctrl or Cmd+F on the grid opens a
 * search of the sheet's values and formulas on both versions; Enter and Shift+Enter step through
 * the matches in the grid's order, each selected and scrolled to, and the count is announced.
 */
import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import type { AxisEntry, CellModel, SheetModel, WorkbookModel } from '../../src/engine/browser';
import type { SheetDiff, WorkbookDiff } from '../../src/shared/api/engine';
import { WINDOW_COLUMNS_FROM } from '../../src/web/components/sheet-grid/Grid';
import { XlsxDiffView } from '../../src/web/components/xlsx-diff/XlsxDiffView';
import { drawnCell, layOutGrids } from './grid-layout';
import { until } from './page-clock';

const ROWS = 300;
const COLS = 60;
const same = (n: number): AxisEntry => ({ old: n, new: n, status: 'same' });
const cell = (r: number, c: number, text: string, formula?: string): CellModel => ({
  r,
  c,
  value: text,
  text,
  ...(formula ? { formula } : {}),
});

function sheetOf(cells: CellModel[]): SheetModel {
  return {
    name: 'Model',
    rowCount: ROWS,
    colCount: COLS,
    cells: Object.fromEntries(cells.map((c) => [`${c.r}:${c.c}`, c])),
    colWidths: {},
    merges: [],
    notes: {},
    noteAuthors: {},
  } as unknown as SheetModel;
}

// "rent": the earlier value of a changed cell (B5), a formula (A7) and a far cell (BC250)
const BEFORE = {
  sheets: [sheetOf([cell(5, 2, 'Old rent'), cell(250, 55, 'Rent')])],
} as WorkbookModel;
const AFTER = {
  sheets: [
    sheetOf([
      cell(5, 2, 'New'),
      cell(7, 1, '200', 'Rent*2'),
      cell(250, 55, 'Rent'),
      cell(9, 9, 'x'),
    ]),
  ],
} as WorkbookModel;
const SHEET = {
  status: 'modified',
  oldName: 'Model',
  newName: 'Model',
  rows: Array.from({ length: ROWS }, (_, i) => same(i + 1)),
  cols: Array.from({ length: COLS }, (_, i) => same(i + 1)),
  changes: [
    {
      type: 'input',
      oldR: 5,
      oldC: 2,
      newR: 5,
      newC: 2,
      oldAddr: 'B5',
      newAddr: 'B5',
      before: { text: 'Old rent' },
      after: { text: 'New' },
    },
  ],
  runs: [{ type: 'input', r1: 5, c1: 2, r2: 5, c2: 2, range: 'B5', count: 1, first: 0 }],
  structural: [],
  counts: {
    input: 1,
    formula: 0,
    recalc: 0,
    format: 0,
    hardcoded: 0,
    rowsInserted: 0,
    rowsDeleted: 0,
    colsInserted: 0,
    colsDeleted: 0,
  },
} as unknown as SheetDiff;
const DIFF = {
  sheets: [SHEET],
  counts: { ...SHEET.counts, sheetsAdded: 0, sheetsRemoved: 0, sheetsRenamed: 0, sheetsChanged: 1 },
} as unknown as WorkbookDiff;

layOutGrids({ viewPx: 400, rows: ROWS });

function show(): void {
  render(<XlsxDiffView diff={DIFF} before={BEFORE} after={AFTER} />);
}

const box = (): HTMLInputElement => screen.getByRole('searchbox', { name: 'Find in this sheet' });
const said = (): string => screen.getByTestId('find-count').textContent ?? '';
const selectedKey = (): string | null =>
  document.querySelector('[data-testid="diff-grid"] td.sel')?.getAttribute('data-k') ?? null;

async function openFind(): Promise<void> {
  fireEvent.click(drawnCell(1, 1));
  act(() => drawnCell(1, 1).focus());
  fireEvent.keyDown(drawnCell(1, 1), { key: 'f', ctrlKey: true });
  await waitFor(() => expect(document.activeElement).toBe(box()));
}

describe('find in this sheet', () => {
  it('a sheet this wide draws only some columns, which the browser’s own find cannot see past', () => {
    expect(COLS).toBeGreaterThan(WINDOW_COLUMNS_FROM);
    show();
    expect(document.querySelector('td[data-k="new:250:55"]')).toBeNull();
  });

  it('Ctrl+F on the grid opens it; Enter and Shift+Enter step through both versions’ values and formulas', async () => {
    show();
    await openFind();
    fireEvent.change(box(), { target: { value: 'rent' } });
    await until(() => said() === '1 of 3');
    // the changed cell's earlier value, selected where the grid draws it
    expect(selectedKey()).toBe('new:5:2');
    fireEvent.keyDown(box(), { key: 'Enter' });
    await until(() => said() === '2 of 3');
    expect(selectedKey()).toBe('new:7:1');
    fireEvent.keyDown(box(), { key: 'Enter' });
    await until(() => said() === '3 of 3');
    // a column not drawn until now: scrolled to and selected
    await waitFor(() => expect(drawnCell(250, 55).getAttribute('aria-selected')).toBe('true'));
    fireEvent.keyDown(box(), { key: 'Enter' });
    await until(() => said() === '1 of 3');
    fireEvent.keyDown(box(), { key: 'Enter', shiftKey: true });
    await until(() => said() === '3 of 3');
    // the focus stays in the box all along, so typing on refines the search
    expect(document.activeElement).toBe(box());
  });

  it('says when nothing matches', async () => {
    show();
    await openFind();
    fireEvent.change(box(), { target: { value: 'nowhere' } });
    await until(() => said() === 'No matches');
  });

  it('Escape closes it and gives the focus back to the selected cell', async () => {
    show();
    await openFind();
    fireEvent.change(box(), { target: { value: 'rent' } });
    await until(() => said() === '1 of 3');
    fireEvent.keyDown(box(), { key: 'Escape' });
    await waitFor(() => expect(document.activeElement).toBe(drawnCell(5, 2)));
    expect(screen.queryByRole('searchbox')).toBeNull();
  });

  it('a Find button opens it too, for those not using the keyboard', async () => {
    show();
    fireEvent.click(screen.getByRole('button', { name: 'Find in this sheet' }));
    await waitFor(() => expect(document.activeElement).toBe(box()));
  });
});
