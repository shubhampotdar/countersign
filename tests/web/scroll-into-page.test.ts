// @vitest-environment jsdom
/**
 * A cell found with "Find in this sheet" on a phone (seventeenth look, should 2): the grid
 * scrolled the cell into its own view, but the grid itself can sit below the window or under the
 * top bar, so the match was off screen. Asked to, the page is scrolled too, so the cell lands
 * between the top bar and the window's bottom edge. Without asking, the page never moves (a
 * change chosen from the list leaves it where the reader put it).
 */
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { scrollWithin } from '../../src/web/components/sheet-grid/scroll';

const TOP_BAR = 56;
const WINDOW_HEIGHT = 812;

function rect(top: number, height: number, left = 0, width = 100): DOMRect {
  return {
    top,
    bottom: top + height,
    left,
    right: left + width,
    height,
    width,
    x: left,
    y: top,
    toJSON: () => ({}),
  };
}

/** A grid whose box is at `gridTop` in the window and a cell inside it, already in the grid's own view. */
function gridWithCell(gridTop: number): { container: HTMLElement; cell: HTMLElement } {
  document.body.innerHTML = `<header class="topbar"></header><div class="grid-wrap"><table><tbody><tr><td></td></tr></tbody></table></div>`;
  const bar = document.querySelector<HTMLElement>('header.topbar') as HTMLElement;
  const container = document.querySelector<HTMLElement>('.grid-wrap') as HTMLElement;
  const cell = document.querySelector<HTMLElement>('td') as HTMLElement;
  bar.getBoundingClientRect = () => rect(0, TOP_BAR, 0, 375);
  container.getBoundingClientRect = () => rect(gridTop, 400, 0, 375);
  Object.defineProperty(container, 'clientHeight', { value: 400 });
  Object.defineProperty(container, 'clientWidth', { value: 375 });
  cell.getBoundingClientRect = () => rect(gridTop + 100, 24, 60, 100);
  container.scrollTo = vi.fn();
  return { container, cell };
}

describe('a cell brought into view', () => {
  const scrollBy = vi.fn();
  beforeEach(() => {
    scrollBy.mockClear();
    vi.stubGlobal('scrollBy', scrollBy);
    vi.stubGlobal('innerHeight', WINDOW_HEIGHT);
  });

  it('scrolls the page too, when asked, if the grid has the cell below the window', () => {
    const { container, cell } = gridWithCell(900); // the cell at 1000 px, the window 812 px tall
    scrollWithin(container, cell, { page: true });
    expect(scrollBy).toHaveBeenCalledTimes(1);
    const [[{ top }]] = scrollBy.mock.calls as [[{ top: number }]];
    const landsAt = 1000 - top;
    expect(landsAt).toBeGreaterThanOrEqual(TOP_BAR);
    expect(landsAt + 24).toBeLessThanOrEqual(WINDOW_HEIGHT);
  });

  it('scrolls the page down to a cell under the top bar', () => {
    const { container, cell } = gridWithCell(-80); // the cell at 20 px, under the 56 px bar
    scrollWithin(container, cell, { page: true });
    const [[{ top }]] = scrollBy.mock.calls as [[{ top: number }]];
    expect(20 - top).toBeGreaterThanOrEqual(TOP_BAR);
  });

  it('leaves the page alone when the cell is already on screen', () => {
    const { container, cell } = gridWithCell(200);
    scrollWithin(container, cell, { page: true });
    expect(scrollBy).not.toHaveBeenCalled();
  });

  it('never moves the page unless asked', () => {
    const { container, cell } = gridWithCell(900);
    scrollWithin(container, cell);
    expect(scrollBy).not.toHaveBeenCalled();
  });
});
