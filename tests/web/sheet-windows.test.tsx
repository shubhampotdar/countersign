// @vitest-environment jsdom
/**
 * R5: a comparison of two stored versions draws its sheet from windows the server sends as the
 * view moves, and follows formulas on the server, so the page never needs either whole workbook.
 */
import {
  act,
  fireEvent,
  render,
  renderHook,
  screen,
  waitFor,
  within,
} from '@testing-library/react';
import { useSheetWindows } from '../../src/web/components/xlsx-diff/useSheetWindows';
import { TILES_AT_ONCE } from '../../src/web/components/xlsx-diff/tile-queue';
import { describe, expect, it, vi } from 'vitest';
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
import { drawnCell, layOutGrids, ROW_PX } from './grid-layout';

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

  it('keeps which cells a window cut, for reading them whole before a copy', () => {
    const first = withWindow(undefined, {
      ...answer([1, 100], [1, 3], [cell(1, 1, 'Rent')]),
      clippedCells: ['1:1'],
    });
    const both = withWindow(first, {
      ...answer([101, 100], [1, 3], []),
      clippedCells: ['150:2'],
    });
    expect([...(both.cut ?? [])]).toEqual(['1:1', '150:2']);
    expect(withWindow(undefined, answer([1, 100], [1, 3], [])).cut).toBeUndefined();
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

  it('follows formulas and finds by the request’s row keys, in a request’s comparison', async () => {
    const TRACE_CR = `${TRACE}&cr=5`;
    const FIND_CR = '/versions/7/compare/8/find?sheet=Model&q=total&cr=5';
    const api = fakeApi({
      [windowOf(7)]: answer([1, 100], [1, 3], [cell(2, 2, '1,000')]),
      [windowOf(8)]: answer([1, 100], [1, 3], [cell(2, 2, '1,100')]),
      [TRACE_CR]: { trace: { feeds: ['IRR'], feedsCount: 1 } },
      [FIND_CR]: { matches: [{ side: 'new', r: 2, c: 2, in: 'value' }], count: 1, more: false },
    });
    render(<XlsxDiffView diff={DIFF} versions={{ before: 7, after: 8 }} crId={5} />);
    await waitFor(() => drawnCell(2, 2));
    fireEvent.click(drawnCell(2, 2));
    await waitFor(() => expect(screen.getByTestId('cell-feeds').textContent).toContain('IRR'));
    fireEvent.click(screen.getByRole('button', { name: 'Find in this sheet' }));
    const box = await screen.findByRole('searchbox', { name: 'Find in this sheet' });
    fireEvent.change(box, { target: { value: 'total' } });
    await waitFor(() => expect(screen.getByTestId('find-count').textContent).toBe('1 of 1'));
    expect(
      api.calls.map((c) => c.path).filter((p) => p.includes('/trace/') || p.includes('/find')),
    ).toEqual([TRACE_CR, FIND_CR]);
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

  it('cell details say a side is loading, not that the cell was empty (fifteenth look, should 7)', async () => {
    fakeApi({
      [windowOf(7)]: () => new Promise(() => undefined),
      [windowOf(8)]: answer([1, 100], [1, 3], [cell(2, 2, '1,100')]),
    });
    show();
    await waitFor(() => drawnCell(2, 2));
    fireEvent.click(drawnCell(2, 2));
    const before = await screen.findByTestId('cell-before');
    expect(before.textContent).toContain('Loading…');
    expect(before.textContent).not.toContain('(empty)');
    await waitFor(() => expect(screen.getByTestId('cell-after').textContent).toContain('1,100'));
    expect(before.textContent).toContain('Loading…');
  });

  it('cell details say a side could not be loaded, and Try again asks for it again', async () => {
    let fails = true;
    const api = fakeApi({
      [windowOf(7)]: () =>
        fails
          ? failing(500, 'Something went wrong.')()
          : answer([1, 100], [1, 3], [cell(2, 2, '1,000')]),
      [windowOf(8)]: answer([1, 100], [1, 3], [cell(2, 2, '1,100')]),
    });
    show();
    await waitFor(() => drawnCell(2, 2));
    fireEvent.click(drawnCell(2, 2));
    await waitFor(() =>
      expect(screen.getByTestId('cell-before').textContent).toContain('could not be loaded'),
    );
    fails = false;
    fireEvent.click(screen.getByRole('button', { name: 'Try again' }));
    await waitFor(() => expect(screen.getByTestId('cell-before').textContent).toContain('1,000'));
    expect(api.calls.filter((c) => c.path === windowOf(7))).toHaveLength(2);
  });

  it('follows a trace to a cell in a tile not loaded yet: that tile is asked for, and the cell shown', async () => {
    const INPUT = {
      type: 'input',
      oldR: 250,
      oldC: 3,
      newR: 250,
      newC: 3,
      oldAddr: 'C250',
      newAddr: 'C250',
      before: { text: '5' },
      after: { text: '6' },
    };
    // each change in a run of its own, as the engine lists them
    const far = {
      ...SHEET,
      changes: [...SHEET.changes, INPUT],
      runs: [
        { type: 'recalc', r1: 2, c1: 2, r2: 2, c2: 2, range: 'B2', count: 1, first: 0 },
        { type: 'input', r1: 250, c1: 3, r2: 250, c2: 3, range: 'C250', count: 1, first: 1 },
      ],
    } as unknown as SheetDiff;
    const api = fakeApi({
      [windowOf(7)]: answer([1, 100], [1, 3], [cell(2, 2, '1,000')]),
      [windowOf(8)]: answer([1, 100], [1, 3], [cell(2, 2, '1,100')]),
      [windowOf(7, 201)]: answer([201, 100], [1, 3], [cell(250, 3, '5')]),
      [windowOf(8, 201)]: answer([201, 100], [1, 3], [cell(250, 3, '6')]),
      [TRACE]: {
        trace: {
          movedBy: [
            {
              kind: 'input',
              sheet: 'Model',
              range: 'C250',
              count: 1,
              focus: { sheet: 'Model', r: 250, c: 3, side: 'new' },
            },
          ],
        },
      },
    });
    render(<XlsxDiffView diff={{ ...DIFF, sheets: [far] }} versions={{ before: 7, after: 8 }} />);
    await waitFor(() => drawnCell(2, 2));
    fireEvent.click(drawnCell(2, 2));
    expect(api.calls.some((c) => c.path === windowOf(8, 201))).toBe(false);
    fireEvent.click(await screen.findByTestId('cell-driver'));
    // the cell is selected and drawn; a browser then scrolls to it, which jsdom (no layout) cannot
    await waitFor(() => expect(drawnCell(250, 3).getAttribute('aria-selected')).toBe('true'));
    const wrap = drawnCell(250, 3).closest<HTMLElement>('.grid-wrap');
    if (!wrap) throw new Error('no grid');
    wrap.scrollTop = 240 * ROW_PX;
    fireEvent.scroll(wrap);
    await waitFor(() => expect(drawnCell(250, 3).textContent).toContain('6'));
    expect(screen.getByTestId('cell-after').textContent).toContain('6');
    expect(screen.getByTestId('cell-before').textContent).toContain('5');
  });

  it('copies a range reaching rows not loaded: their tiles are fetched first, then the whole range is copied', async () => {
    const writeText = vi.fn(async () => undefined);
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { writeText } });
    try {
      const api = fakeApi({
        [windowOf(7)]: answer([1, 100], [1, 3], [cell(2, 2, '1,000')]),
        [windowOf(8)]: answer([1, 100], [1, 3], [cell(2, 2, '1,100')]),
        [windowOf(8, 101)]: answer([101, 100], [1, 3], []),
        [windowOf(8, 201)]: answer([201, 100], [1, 3], [cell(300, 3, 'Total')]),
      });
      show();
      await waitFor(() => expect(drawnCell(2, 2).textContent).toContain('1,100'));
      fireEvent.click(drawnCell(2, 2));
      act(() => drawnCell(2, 2).focus());
      // from B2 to the last cell of the sheet: C300
      fireEvent.keyDown(drawnCell(2, 2), { key: 'End', ctrlKey: true, shiftKey: true });
      await waitFor(() => expect(document.activeElement).toBe(drawnCell(300, 3)));
      const event = new Event('copy', { bubbles: true, cancelable: true });
      Object.assign(event, { clipboardData: { setData: vi.fn() } });
      act(() => {
        drawnCell(300, 3).dispatchEvent(event);
      });
      await waitFor(() => expect(writeText).toHaveBeenCalledTimes(1));
      const lines = (writeText.mock.calls[0] as unknown as [string])[0].split('\n');
      expect(lines).toHaveLength(299);
      expect(lines[0]).toBe('1,100\t');
      expect(lines.at(-1)).toBe('\tTotal');
      expect(api.calls.some((c) => c.path === windowOf(8, 101))).toBe(true);
      expect(screen.getByTestId('copy-note').textContent).toBe('Copied 598 cells.');
    } finally {
      Reflect.deleteProperty(navigator, 'clipboard');
    }
  });

  it('finds in the whole sheet on the server, steps to a match in a tile not loaded, and says a refusal', async () => {
    const FIND = '/versions/7/compare/8/find?sheet=Model&q=total';
    const api = fakeApi({
      [windowOf(7)]: answer([1, 100], [1, 3], [cell(2, 2, '1,000')]),
      [windowOf(8)]: answer([1, 100], [1, 3], [cell(2, 2, '1,100')]),
      [windowOf(7, 201)]: answer([201, 100], [1, 3], []),
      [windowOf(8, 201)]: answer([201, 100], [1, 3], [cell(300, 3, 'Total')]),
      // the server's order (the later side first); the page puts them in the grid's
      [`${FIND}s`]: failing(429, 'Too many searches. Try again in 20 seconds.'),
      [FIND]: {
        matches: [
          { side: 'new', r: 300, c: 3, in: 'value' },
          { side: 'old', r: 2, c: 2, in: 'formula' },
        ],
        count: 2,
        more: false,
      },
    });
    show();
    await waitFor(() => expect(drawnCell(2, 2).textContent).toContain('1,100'));
    fireEvent.click(screen.getByRole('button', { name: 'Find in this sheet' }));
    const box = await screen.findByRole('searchbox', { name: 'Find in this sheet' });
    fireEvent.change(box, { target: { value: 'total' } });
    await waitFor(() => expect(screen.getByTestId('find-count').textContent).toBe('1 of 2'));
    expect(drawnCell(2, 2).getAttribute('aria-selected')).toBe('true');
    fireEvent.keyDown(box, { key: 'Enter' });
    await waitFor(() => expect(screen.getByTestId('find-count').textContent).toBe('2 of 2'));
    await waitFor(() => expect(drawnCell(300, 3).getAttribute('aria-selected')).toBe('true'));
    expect(api.calls.filter((c) => c.path === FIND)).toHaveLength(1);
    fireEvent.change(box, { target: { value: 'totals' } });
    await waitFor(() =>
      expect(screen.getByTestId('find-count').textContent).toBe(
        'Could not search: Too many searches. Try again in 20 seconds.',
      ),
    );
  });

  it('counts a cell found on both versions once, as it is drawn once (sixteenth look, must 2)', async () => {
    const FIND = '/versions/7/compare/8/find?sheet=Model&q=r2c2';
    fakeApi({
      [windowOf(7)]: answer([1, 100], [1, 3], [cell(2, 2, 'R2C2')]),
      [windowOf(8)]: answer([1, 100], [1, 3], [cell(2, 2, 'R2C2')]),
      // an unchanged cell matches on both sides: the server lists it twice
      [FIND]: {
        matches: [
          { side: 'new', r: 2, c: 2, in: 'value' },
          { side: 'old', r: 2, c: 2, in: 'value' },
        ],
        count: 2,
        more: false,
      },
    });
    show();
    await waitFor(() => expect(drawnCell(2, 2).textContent).toContain('R2C2'));
    fireEvent.click(screen.getByRole('button', { name: 'Find in this sheet' }));
    const box = await screen.findByRole('searchbox', { name: 'Find in this sheet' });
    fireEvent.change(box, { target: { value: 'r2c2' } });
    await waitFor(() => expect(screen.getByTestId('find-count').textContent).toBe('1 of 1'));
  });

  it('asks the server for the words as the page searches them: without spaces around (seventeenth look)', async () => {
    // only the trimmed words are answered: "  r2c2 " sent as typed would be a 404
    fakeApi({
      [windowOf(7)]: answer([1, 100], [1, 3], [cell(2, 2, 'R2C2')]),
      [windowOf(8)]: answer([1, 100], [1, 3], [cell(2, 2, 'R2C2')]),
      '/versions/7/compare/8/find?sheet=Model&q=r2c2': {
        matches: [{ side: 'new', r: 2, c: 2, in: 'value' }],
        count: 1,
        more: false,
      },
    });
    show();
    await waitFor(() => expect(drawnCell(2, 2).textContent).toContain('R2C2'));
    fireEvent.click(screen.getByRole('button', { name: 'Find in this sheet' }));
    const box = await screen.findByRole('searchbox', { name: 'Find in this sheet' });
    fireEvent.change(box, { target: { value: '  r2c2 ' } });
    await waitFor(() => expect(screen.getByTestId('find-count').textContent).toBe('1 of 1'));
  });

  it('copies a range across many tiles, limited by its cells only, asking a few tiles at a time (sixteenth look, should 3)', async () => {
    // A1:C2500 is 7,500 cells across 25 tiles: each is fetched, never more than three at once
    const TALL = 2500;
    let inFlight = 0;
    let most = 0;
    const routes: Record<string, () => Promise<SheetWindow>> = {};
    for (let row = 1; row <= TALL; row += TILE_ROWS) {
      const tile = answer([row, TILE_ROWS], [1, 3], [cell(row + TILE_ROWS - 1, 3, `end ${row}`)]);
      routes[windowOf(8, row)] = () => {
        inFlight += 1;
        most = Math.max(most, inFlight);
        return new Promise((resolve) =>
          setTimeout(() => {
            inFlight -= 1;
            resolve({ ...tile, sheet: { ...tile.sheet, rowCount: TALL } });
          }, 5),
        );
      };
    }
    const api = fakeApi(routes);
    const { result } = renderHook(() =>
      useSheetWindows({ versionId: 8, sheetName: 'Model', rows: null, cols: null }),
    );
    const cells = Array.from({ length: TALL }, (_, i) =>
      [1, 2, 3].map((c) => ({ r: i + 1, c })),
    ).flat();
    const sheet = await result.current.cellsFor(cells);
    expect(sheet?.cells[`${TALL}:3`]?.text).toBe(`end ${TALL - TILE_ROWS + 1}`);
    expect(api.calls.filter((c) => c.path.includes('/sheet-window'))).toHaveLength(25);
    expect(most).toBeLessThanOrEqual(TILES_AT_ONCE);
  });

  it('says politely that the server is busy while it waits to ask again, with no alert (sixteenth look, should 6)', async () => {
    let refused = false;
    fakeApi({
      [windowOf(7)]: answer([1, 100], [1, 3], [cell(2, 2, '1,000')]),
      [windowOf(8)]: () => {
        if (refused) return answer([1, 100], [1, 3], [cell(2, 2, '1,100')]);
        refused = true;
        return Response.json(
          { error: 'Too busy.', code: 'rate_limited', requestId: 'req-test-1' },
          { status: 429, headers: { 'Retry-After': '1' } },
        );
      },
    });
    show();
    await waitFor(() =>
      expect(screen.getByTestId('cells-busy').textContent).toBe('Loading… (the server is busy)'),
    );
    expect(screen.queryByTestId('cells-error')).toBeNull();
    expect(screen.queryByRole('alert')).toBeNull();
    await waitFor(() => expect(drawnCell(2, 2).textContent).toContain('1,100'), { timeout: 3000 });
    expect(screen.getByTestId('cells-busy').textContent).toBe('');
  });

  it('cell details show the earlier version’s box, saying Loading…, while its tile is on its way (sixteenth look)', async () => {
    // an unchanged cell has no change to give its earlier value: the box waits for the tile
    fakeApi({
      [windowOf(7)]: () => new Promise(() => undefined),
      [windowOf(8)]: answer([1, 100], [1, 3], [cell(2, 2, '1,100'), cell(3, 3, 'Rent')]),
    });
    show();
    await waitFor(() => expect(drawnCell(3, 3).textContent).toContain('Rent'));
    fireEvent.click(drawnCell(3, 3));
    const before = await screen.findByTestId('cell-before');
    expect(before.textContent).toContain('Loading…');
  });
});

/** A text longer than the page is shown: the window gives its first TEXT_SHOWN characters. */
const LONG = 'Clause '.repeat(428);
const CUT = `${LONG.slice(0, 1999)}…`;
const cellText = (row: number, col: number): string =>
  `/versions/8/cell-text?sheet=Model&row=${row}&col=${col}`;

/** Copies B1:C2 of the later version, and gives what was put on the clipboard. */
async function copyB1toC2(): Promise<ReturnType<typeof vi.fn>> {
  const writeText = vi.fn(async (_text: string) => undefined);
  Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { writeText } });
  show();
  await waitFor(() => expect(drawnCell(1, 2).textContent).toContain('Clause'));
  fireEvent.click(drawnCell(1, 2));
  fireEvent.click(drawnCell(2, 3), { shiftKey: true });
  const event = new Event('copy', { bubbles: true, cancelable: true });
  Object.assign(event, { clipboardData: { setData: vi.fn() } });
  act(() => {
    drawnCell(2, 3).dispatchEvent(event);
  });
  return writeText;
}

/** The later version's window cuts B1. */
const windows = (): Record<string, unknown> => ({
  [windowOf(7)]: answer([1, 100], [1, 3], []),
  [windowOf(8)]: {
    ...answer([1, 100], [1, 3], [cell(1, 2, CUT), cell(2, 2, '1,100')]),
    clipped: true,
    clippedCells: ['1:2'],
  },
});

describe('a cell longer than the page shows (eighteenth look, must 1)', () => {
  it('is read whole before it is copied, never copied cut short', async () => {
    const api = fakeApi({
      ...windows(),
      [cellText(1, 2)]: { cell: cell(1, 2, LONG), note: null, noteAuthor: null },
    });
    try {
      const writeText = await copyB1toC2();
      await waitFor(() => expect(writeText).toHaveBeenCalledTimes(1));
      expect(writeText.mock.calls[0]?.[0]).toBe(`${LONG}\t\n1,100\t`);
      expect(screen.getByTestId('copy-note').textContent).toBe('Copied 4 cells.');
      // only the cut cell is read alone
      expect(api.calls.filter((c) => c.path.includes('/cell-text'))).toHaveLength(1);
    } finally {
      Reflect.deleteProperty(navigator, 'clipboard');
    }
  });

  it('that could not be read whole is not copied at all, and the note says why', async () => {
    fakeApi({ ...windows(), [cellText(1, 2)]: failing(503, 'The server is busy.') });
    try {
      const writeText = await copyB1toC2();
      await waitFor(() =>
        expect(screen.getByTestId('copy-note').textContent).toBe(
          'Nothing was copied: B1 is longer than the page shows, and it could not be read whole: The server is busy.',
        ),
      );
      expect(writeText).not.toHaveBeenCalled();
    } finally {
      Reflect.deleteProperty(navigator, 'clipboard');
    }
  });

  it('still cut by the server (longer than Excel holds) is not copied at all', async () => {
    fakeApi({
      ...windows(),
      [cellText(1, 2)]: { cell: cell(1, 2, LONG), note: null, noteAuthor: null, clipped: true },
    });
    try {
      const writeText = await copyB1toC2();
      await waitFor(() =>
        expect(screen.getByTestId('copy-note').textContent).toBe(
          'Nothing was copied: B1 holds more than 32,767 characters, more than Excel keeps in a cell, so it cannot be copied whole.',
        ),
      );
      expect(writeText).not.toHaveBeenCalled();
    } finally {
      Reflect.deleteProperty(navigator, 'clipboard');
    }
  });

  it('says so in cell details, with a way to show all of it', async () => {
    fakeApi({
      ...windows(),
      [cellText(1, 2)]: { cell: cell(1, 2, LONG), note: null, noteAuthor: null },
    });
    show();
    await waitFor(() => expect(drawnCell(1, 2).textContent).toContain('Clause'));
    fireEvent.click(drawnCell(1, 2));
    const after = screen.getByTestId('cell-after');
    expect(after.textContent).toContain('Shown cut at 2,000 characters.');
    // pressed from the keyboard: the button goes once all is shown, so the focus moves to the text,
    // which is read out from there, never dropped to the page (nineteenth look, should 4)
    const showAll = within(after).getByRole('button', { name: 'Show all' });
    showAll.focus();
    fireEvent.click(showAll);
    await waitFor(() => expect(within(after).getByTestId('cell-value').textContent).toBe(LONG));
    expect(after.textContent).not.toContain('Shown cut');
    expect(document.activeElement).toBe(within(after).getByTestId('cell-value'));
  });
});
