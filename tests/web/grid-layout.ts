/**
 * jsdom lays nothing out and keeps no scroll position, so a virtualised grid draws no rows. This
 * gives the scrolled view and its rows the sizes a browser would, and remembers where each element
 * was scrolled to (down and across), for the tests in one file.
 */
import { afterAll, beforeAll } from 'vitest';

/** A row's height, as sheet-grid.css fixes it. */
export const ROW_PX = 25;

export function layOutGrids({ viewPx, rows }: { viewPx: number; rows: number }): void {
  const sizes = {
    clientHeight: viewPx,
    clientWidth: 800,
    offsetWidth: 800,
    // room enough across for the widest sheet a test draws, so a scroll across is not cut short
    scrollWidth: 100_000,
    offsetHeight: ROW_PX,
    scrollHeight: (rows + 1) * ROW_PX,
  };
  const scrolled = new WeakMap<HTMLElement, number>();
  const across = new WeakMap<HTMLElement, number>();
  const saved = new Map<string, PropertyDescriptor | undefined>();
  beforeAll(() => {
    for (const name of [...Object.keys(sizes), 'scrollTop', 'scrollLeft']) {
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
    Object.defineProperty(HTMLElement.prototype, 'scrollLeft', {
      configurable: true,
      get(this: HTMLElement) {
        return across.get(this) ?? 0;
      },
      set(this: HTMLElement, left: number) {
        across.set(this, left);
      },
    });
  });
  afterAll(() => {
    for (const [name, descriptor] of saved) {
      if (descriptor) Object.defineProperty(HTMLElement.prototype, name, descriptor);
      else Reflect.deleteProperty(HTMLElement.prototype, name);
    }
  });
}

/** A drawn cell of a grid's new side, by row and column number. */
export function drawnCell(r: number, c: number): HTMLElement {
  const found = document.querySelector<HTMLElement>(`td[data-k="new:${r}:${c}"]`);
  if (!found) throw new Error(`cell ${r},${c} is not drawn`);
  return found;
}
