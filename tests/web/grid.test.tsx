// @vitest-environment jsdom
/**
 * The compared sheet as an ARIA grid: only the rows in view are drawn, one cell is in the Tab
 * order, and the arrow keys move the selection and the focus together.
 */
import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { useState, type ReactElement } from 'react';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { AxisEntry } from '../../src/engine/browser';
import type { Selection } from '../../src/web/components/sheet-grid/addresses';
import { Grid } from '../../src/web/components/sheet-grid/Grid';

const VIEW_PX = 400;
const ROW_PX = 25;
const ROWS = 200;

const same = (n: number): AxisEntry => ({ old: n, new: n, status: 'same' });
const rows = Array.from({ length: ROWS }, (_, i) => same(i + 1));
const cols = [same(1), same(2), same(3)];

function Harness(): ReactElement {
  const [selected, setSelected] = useState<Selection | null>(null);
  return <Grid rows={rows} cols={cols} selected={selected} onSelect={setSelected} />;
}

// jsdom lays nothing out and keeps no scroll position: give the scrolled view and its rows the
// sizes a browser would, and remember where each element was scrolled to
const sizes = {
  clientHeight: VIEW_PX,
  clientWidth: 800,
  offsetHeight: ROW_PX,
  scrollHeight: (ROWS + 1) * ROW_PX,
};
const scrolled = new WeakMap<HTMLElement, number>();
const saved = new Map<string, PropertyDescriptor | undefined>();
beforeAll(() => {
  for (const name of [...Object.keys(sizes), 'scrollTop']) {
    saved.set(name, Object.getOwnPropertyDescriptor(HTMLElement.prototype, name));
  }
  for (const [name, value] of Object.entries(sizes)) {
    Object.defineProperty(HTMLElement.prototype, name, { configurable: true, get: () => value });
  }
  Object.defineProperty(HTMLElement.prototype, 'scrollTop', {
    configurable: true,
    get(this: HTMLElement) {
      return scrolled.get(this) ?? 0;
    },
    set(this: HTMLElement, top: number) {
      scrolled.set(this, top);
    },
  });
});
afterAll(() => {
  for (const [name, descriptor] of saved) {
    if (descriptor) Object.defineProperty(HTMLElement.prototype, name, descriptor);
    else Reflect.deleteProperty(HTMLElement.prototype, name);
  }
});

const cell = (r: number, c: number): HTMLElement => {
  const found = document.querySelector<HTMLElement>(`td[data-k="new:${r}:${c}"]`);
  if (!found) throw new Error(`cell ${r},${c} is not drawn`);
  return found;
};

describe('the sheet grid', () => {
  it('describes its size and draws only the rows in view', () => {
    render(<Harness />);
    const grid = screen.getByRole('grid');
    expect(grid.getAttribute('aria-rowcount')).toBe(String(ROWS + 1));
    expect(grid.getAttribute('aria-colcount')).toBe('4');
    const drawn = document.querySelectorAll('tbody tr[data-index]').length;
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
