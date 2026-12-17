// @vitest-environment jsdom
/**
 * The compared sheet as an ARIA grid: only the rows in view are drawn, one cell is in the Tab
 * order, and the arrow keys move the selection and the focus together.
 */
import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { useState, type ReactElement } from 'react';
import { describe, expect, it } from 'vitest';
import type { AxisEntry } from '../../src/engine/browser';
import type { Selection } from '../../src/web/components/sheet-grid/addresses';
import { Grid } from '../../src/web/components/sheet-grid/Grid';
import { drawnCell, layOutGrids } from './grid-layout';

const VIEW_PX = 400;
const ROWS = 200;

const same = (n: number): AxisEntry => ({ old: n, new: n, status: 'same' });
const rows = Array.from({ length: ROWS }, (_, i) => same(i + 1));
const cols = [same(1), same(2), same(3)];

function Harness(): ReactElement {
  const [selected, setSelected] = useState<Selection | null>(null);
  return <Grid rows={rows} cols={cols} selected={selected} onSelect={setSelected} testId="grid" />;
}

layOutGrids({ viewPx: VIEW_PX, rows: ROWS });
const cell = drawnCell;

describe('the sheet grid', () => {
  it('describes its size and draws only the rows in view', () => {
    render(<Harness />);
    const grid = screen.getByRole('grid');
    expect(grid.getAttribute('aria-rowcount')).toBe(String(ROWS + 1));
    expect(grid.getAttribute('aria-colcount')).toBe('4');
    const drawn = document.querySelectorAll('tbody tr[aria-rowindex]').length;
    expect(drawn).toBeGreaterThan(0);
    expect(drawn).toBeLessThan(ROWS / 2);
  });

  it('puts exactly one cell in the Tab order', () => {
    render(<Harness />);
    const tabbable = document.querySelectorAll('td[tabindex="0"]');
    expect(tabbable).toHaveLength(1);
    expect(tabbable[0]).toBe(cell(1, 1));
  });

  it('moves the selection and the focus with the arrow keys', async () => {
    render(<Harness />);
    act(() => cell(1, 1).focus());
    fireEvent.keyDown(cell(1, 1), { key: 'ArrowDown' });
    await waitFor(() => expect(document.activeElement).toBe(cell(2, 1)));
    expect(cell(2, 1).getAttribute('aria-selected')).toBe('true');
    expect(cell(2, 1).tabIndex).toBe(0);
    expect(cell(1, 1).tabIndex).toBe(-1);
    fireEvent.keyDown(cell(2, 1), { key: 'End' });
    await waitFor(() => expect(document.activeElement).toBe(cell(2, 3)));
  });

  it('leaves Alt+arrow (back, forward) and Cmd or Ctrl with an arrow to the browser (review of B4)', () => {
    render(<Harness />);
    act(() => cell(1, 1).focus());
    expect(fireEvent.keyDown(cell(1, 1), { key: 'ArrowLeft', altKey: true })).toBe(true);
    expect(fireEvent.keyDown(cell(1, 1), { key: 'ArrowDown', metaKey: true })).toBe(true);
    expect(fireEvent.keyDown(cell(1, 1), { key: 'Enter', ctrlKey: true })).toBe(true);
    expect(document.activeElement).toBe(cell(1, 1));
  });

  it('draws and focuses a row far below when Ctrl+End jumps to the last cell', async () => {
    render(<Harness />);
    act(() => cell(1, 1).focus());
    fireEvent.keyDown(cell(1, 1), { key: 'End', ctrlKey: true });
    await waitFor(() => expect(document.activeElement).toBe(cell(ROWS, 3)));
    expect(cell(ROWS, 3).getAttribute('aria-selected')).toBe('true');
  });
});

const scrollTopAfter = async (r: number): Promise<number> => {
  render(<Grid rows={rows} cols={cols} scrollTarget={{ r, c: 1, side: 'new' }} testId="grid" />);
  const view = screen.getByTestId('grid');
  await waitFor(() => cell(r, 1));
  return view.scrollTop;
};
describe('scrolling to a cell asked for', () => {
  it('leaves the view where it is when the cell is already in it', async () => {
    // row 14 ends 375 px down a 400 px view: before the fix, it was centred all the same
    expect(await scrollTopAfter(14)).toBe(0);
  });

  it('scrolls a cell further down into view', async () => {
    expect(await scrollTopAfter(150)).toBeGreaterThan(0);
  });
});

/** Scroll the grid's view as a person would, and let the virtualiser draw. */
async function scrollView(top: number): Promise<void> {
  const view = screen.getByTestId('grid');
  await act(async () => {
    view.scrollTop = top;
    view.dispatchEvent(new Event('scroll'));
    await new Promise((done) => setTimeout(done, 20));
  });
}

/** A workbook's sheets, reduced to a wide one and a narrow one. */
function Sheets({ wide }: { wide: boolean }): ReactElement {
  const [selected, setSelected] = useState<Selection | null>(null);
  return (
    <Grid
      rows={rows}
      cols={wide ? [...cols, same(4), same(5), same(6)] : [same(1), same(2)]}
      selected={selected}
      onSelect={setSelected}
    />
  );
}

describe('keeping the keyboard in the grid (review of B1)', () => {
  it('keeps the focused cell drawn, and focused, when its row scrolls far out of view', async () => {
    render(<Harness />);
    act(() => cell(1, 1).focus());
    fireEvent.keyDown(cell(1, 1), { key: 'ArrowRight' });
    await waitFor(() => expect(document.activeElement).toBe(cell(1, 2)));
    await scrollView(3000);
    expect(document.activeElement).toBe(cell(1, 2));
    fireEvent.keyDown(cell(1, 2), { key: 'ArrowDown' });
    await waitFor(() => expect(document.activeElement).toBe(cell(2, 2)));
  });

  it('offers the first row in view to Tab when nothing was chosen yet', async () => {
    render(<Grid rows={rows} cols={cols} testId="grid" />);
    await scrollView(1000);
    // 1000 px down, the first whole row below the column letters is row 41
    const tabbable = document.querySelectorAll('td[tabindex="0"]');
    expect(tabbable).toHaveLength(1);
    expect(tabbable[0]).toBe(cell(41, 1));
  });

  it('keeps a cell in the Tab order after switching to a narrower sheet', async () => {
    const { rerender } = render(<Sheets wide />);
    act(() => cell(1, 1).focus());
    fireEvent.keyDown(cell(1, 1), { key: 'End' });
    await waitFor(() => expect(document.activeElement).toBe(cell(1, 6)));
    // the selection stays on column F, which the narrow sheet does not have
    rerender(<Sheets wide={false} />);
    expect(document.querySelectorAll('td[tabindex="0"]')).toHaveLength(1);
  });
});

/** A sheet as wide as a model's monthly columns over decades. */
const WIDE = 300;
const wideCols = Array.from({ length: WIDE }, (_, i) => same(i + 1));
const columnsDrawn = (): number =>
  document.querySelectorAll('tbody tr[aria-rowindex]:first-of-type td[data-ci]').length;

function WideHarness(): ReactElement {
  const [selected, setSelected] = useState<Selection | null>(null);
  return (
    <Grid rows={rows} cols={wideCols} selected={selected} onSelect={setSelected} testId="grid" />
  );
}

describe('a wide sheet (R5)', () => {
  it('draws only the columns in view, and still says how many there are', () => {
    render(<WideHarness />);
    expect(screen.getByRole('grid').getAttribute('aria-colcount')).toBe(String(WIDE + 1));
    expect(columnsDrawn()).toBeGreaterThan(0);
    expect(columnsDrawn()).toBeLessThan(WIDE / 4);
    // the undrawn columns keep their room, so the scroll bar is as long as the sheet is wide
    const letters = [...document.querySelectorAll('thead th[scope="col"]')];
    expect(letters.length).toBe(columnsDrawn());
  });

  it('draws and focuses the last column when End jumps to it', async () => {
    render(<WideHarness />);
    act(() => cell(1, 1).focus());
    fireEvent.keyDown(cell(1, 1), { key: 'End' });
    await waitFor(() => expect(document.activeElement).toBe(cell(1, WIDE)));
    expect(cell(1, WIDE).getAttribute('aria-colindex')).toBe(String(WIDE + 1));
  });

  it('draws a cell asked for far to the right, on a row already in view', async () => {
    render(<Grid rows={rows} cols={wideCols} scrollTarget={{ r: 2, c: 250, side: 'new' }} />);
    await waitFor(() => cell(2, 250));
  });

  it('keeps the focused cell drawn when the view scrolls far across', async () => {
    render(<WideHarness />);
    act(() => cell(1, 1).focus());
    const view = screen.getByTestId('grid');
    await act(async () => {
      view.scrollLeft = 20000;
      view.dispatchEvent(new Event('scroll'));
      await new Promise((done) => setTimeout(done, 20));
    });
    expect(document.activeElement).toBe(cell(1, 1));
  });
});
