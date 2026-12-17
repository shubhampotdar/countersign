// @vitest-environment jsdom
/**
 * R5: a comparison of two stored versions draws its sheet from windows the server sends as the
 * view moves, and follows formulas on the server, so the page never needs either whole workbook.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import type { AxisEntry, CellModel } from '../../src/engine/browser';
import type { SheetDiff, WorkbookDiff } from '../../src/shared/api/engine';
import type { SheetWindow } from '../../src/shared/api/versions';
import { XlsxDiffView } from '../../src/web/components/xlsx-diff/XlsxDiffView';
import {
  TILE_COLS,
  TILE_ROWS,
  tilesFor,
  withWindow,
} from '../../src/web/components/xlsx-diff/sheet-windows';
import { sideSpan } from '../../src/web/components/xlsx-diff/view-spans';
import { failing, fakeApi } from './fake-api';
import version from './fixtures/versions-14-view.json';
import { drawnCell, layOutGrids } from './grid-layout';

const ROWS = 300;
const same = (n: number): AxisEntry => ({ old: n, new: n, status: 'same' });
const cell = (r: number, c: number, text: string): CellModel => ({ r, c, value: text, text });

function answer(rows: [number, number], cols: [number, number], cells: CellModel[]): SheetWindow {
  return {
    kind: 'xlsx',
    version: version.version as SheetWindow['version'],
    sheets: [{ name: 'Model', rowCount: ROWS, colCount: 3 }],
    sheet: { name: 'Model', rowCount: ROWS, colCount: 3, colWidths: { 2: 20 }, merges: [] },
    window: { row: rows[0], rows: rows[1], col: cols[0], cols: cols[1] },
    cells,
    notes: {},
    noteAuthors: {},
  };
}

describe('the tiles a view needs', () => {
  it('covers the rows and columns in view with whole tiles', () => {
    expect(tilesFor({ from: 1, to: 30 }, { from: 1, to: 10 })).toEqual([{ row: 1, col: 1 }]);
    expect(tilesFor({ from: 95, to: 130 }, { from: 45, to: 60 })).toEqual([
      { row: 1, col: 1 },
      { row: 1, col: 51 },
      { row: 101, col: 1 },
      { row: 101, col: 51 },
    ]);
  });

  it('stops at the sheet’s end once its size is known', () => {
    expect(
      tilesFor({ from: 1, to: 400 }, { from: 1, to: 120 }, { rowCount: 150, colCount: 3 }),
    ).toEqual([
      { row: 1, col: 1 },
      { row: 101, col: 1 },
    ]);
  });

  it('keeps the server within its bounds', () => {
    expect(TILE_ROWS * TILE_COLS).toBeLessThanOrEqual(20_000);
  });

  it('merges a window into what was loaded before', () => {
    const first = withWindow(undefined, answer([1, 100], [1, 3], [cell(1, 1, 'Rent')]));
    const both = withWindow(first, answer([101, 100], [1, 3], [cell(150, 2, '1,100')]));
    expect(Object.keys(both.cells)).toEqual(['1:1', '150:2']);
    expect(both.colWidths).toEqual({ 2: 20 });
    expect(both.rowCount).toBe(ROWS);
  });
});

describe('the lines of one version in view', () => {
  it('skips the lines only the other version has', () => {
    const rows: AxisEntry[] = [
      same(1),
      { old: null, new: 2, status: 'inserted' },
      { old: 2, new: 3, status: 'same' },
    ];
    expect(sideSpan(rows, [0, 2], 'old')).toEqual({ from: 1, to: 2 });
    expect(sideSpan(rows, [1, 1], 'old')).toBeNull();
    expect(sideSpan(rows, [1, 2], 'new')).toEqual({ from: 2, to: 3 });
  });
});

const SHEET = {
  status: 'modified',
  oldName: 'Model',
  newName: 'Model',
  rows: Array.from({ length: ROWS }, (_, i) => same(i + 1)),
  cols: [same(1), same(2), same(3)],
  changes: [
    {
      type: 'recalc',
      oldR: 2,
      oldC: 2,
      newR: 2,
      newC: 2,
      oldAddr: 'B2',
      newAddr: 'B2',
      before: { text: '1,000' },
      after: { text: '1,100' },
    },
  ],
  runs: [],
  structural: [],
  counts: {
    input: 0,
    formula: 0,
    recalc: 1,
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

const windowOf = (id: number, row = 1): string =>
  `/versions/${id}/sheet-window?sheet=Model&row=${row}&rows=${TILE_ROWS}&col=1&cols=${TILE_COLS}`;
const TRACE = '/versions/7/trace/8?side=new&sheet=Model&r=2&c=2';

layOutGrids({ viewPx: 400, rows: ROWS });

function show(): void {
  render(<XlsxDiffView diff={DIFF} versions={{ before: 7, after: 8 }} />);
}

describe('a comparison of stored versions', () => {
  it('draws the cells in view from each version’s windows, without the whole workbooks', async () => {
    const api = fakeApi({
      [windowOf(7)]: answer([1, 100], [1, 3], [cell(1, 1, 'Rent'), cell(2, 2, '1,000')]),
      [windowOf(8)]: answer([1, 100], [1, 3], [cell(1, 1, 'Rent'), cell(2, 2, '1,100')]),
    });
    show();
    await waitFor(() => expect(drawnCell(2, 2).textContent).toContain('1,100'));
    expect(drawnCell(1, 1).textContent).toContain('Rent');
    // the rows below the view are not asked for until they come into it
    expect(api.calls.some((c) => c.path === windowOf(8, 201))).toBe(false);
    expect(api.calls.filter((c) => c.path.includes('/sheet-window'))).toHaveLength(2);
  });

  it('says when cells could not be loaded, instead of showing an empty sheet as the file', async () => {
    fakeApi({
      [windowOf(7)]: answer([1, 100], [1, 3], []),
      [windowOf(8)]: failing(503, 'The server is busy.'),
    });
    show();
    await waitFor(() => expect(screen.getByTestId('cells-error').textContent).toContain('busy'));
  });

  it('follows the formulas of a changed cell on the server', async () => {
    const api = fakeApi({
      [windowOf(7)]: answer([1, 100], [1, 3], [cell(2, 2, '1,000')]),
      [windowOf(8)]: answer([1, 100], [1, 3], [cell(2, 2, '1,100')]),
      [TRACE]: { trace: { feeds: ['Net margin', 'IRR'], feedsCount: 240 } },
    });
    show();
    await waitFor(() => drawnCell(2, 2));
    fireEvent.click(drawnCell(2, 2));
    await waitFor(() =>
      expect(screen.getByTestId('trace-first-of').textContent).toBe('The first 2 of 240.'),
    );
    expect(screen.getByTestId('cell-feeds').textContent).toContain('Net margin · IRR');
    expect(api.calls.filter((c) => c.path === TRACE)).toHaveLength(1);
  });

  it('does not ask about a cell with nothing to follow', async () => {
    const api = fakeApi({
      [windowOf(7)]: answer([1, 100], [1, 3], [cell(1, 1, 'Rent')]),
      [windowOf(8)]: answer([1, 100], [1, 3], [cell(1, 1, 'Rent')]),
    });
    show();
    await waitFor(() => drawnCell(1, 1));
    fireEvent.click(drawnCell(1, 1));
    expect(api.calls.some((c) => c.path.includes('/trace/'))).toBe(false);
  });

  it('says a trace that failed was not had, rather than that nothing feeds the cell', async () => {
    fakeApi({
      [windowOf(7)]: answer([1, 100], [1, 3], []),
      [windowOf(8)]: answer([1, 100], [1, 3], [cell(2, 2, '1,100')]),
      [TRACE]: failing(503, 'The server is busy.'),
    });
    show();
    await waitFor(() => drawnCell(2, 2));
    fireEvent.click(drawnCell(2, 2));
    await waitFor(() =>
      expect(screen.getByTestId('trace-notice').textContent).toContain('could not be followed'),
    );
    expect(screen.queryByTestId('cell-drivers-none')).toBeNull();
  });
});
