/** Moving around a compared sheet from the keyboard, including past cells that exist on no side. */
import { describe, expect, it } from 'vitest';
import type { AxisEntry } from '../../src/engine/browser';
import { isMoveKey, nextPosition } from '../../src/web/components/sheet-grid/keyboard';

const same = (n: number): AxisEntry => ({ old: n, new: n, status: 'same' });
const inserted = (n: number): AxisEntry => ({ old: null, new: n, status: 'inserted' });
const deleted = (n: number): AxisEntry => ({ old: n, new: null, status: 'deleted' });

const rows = [same(1), same(2), deleted(3), same(4), same(5)];
const cols = [same(1), inserted(2), same(3)];

describe('nextPosition', () => {
  it('moves one cell with the arrow keys and stops at the edges', () => {
    expect(nextPosition('ArrowDown', false, { ri: 0, ci: 0 }, rows, cols, 3)).toEqual({
      ri: 1,
      ci: 0,
    });
    expect(nextPosition('ArrowRight', false, { ri: 0, ci: 0 }, rows, cols, 3)).toEqual({
      ri: 0,
      ci: 1,
    });
    expect(nextPosition('ArrowUp', false, { ri: 0, ci: 0 }, rows, cols, 3)).toBeNull();
    expect(nextPosition('ArrowRight', false, { ri: 4, ci: 2 }, rows, cols, 3)).toBeNull();
  });

  it('steps over the cell where a deleted row meets an inserted column', () => {
    // row 3 was deleted and column B inserted: that cell is in neither sheet
    expect(nextPosition('ArrowDown', false, { ri: 1, ci: 1 }, rows, cols, 3)).toEqual({
      ri: 3,
      ci: 1,
    });
    expect(nextPosition('ArrowRight', false, { ri: 2, ci: 0 }, rows, cols, 3)).toEqual({
      ri: 2,
      ci: 2,
    });
  });

  it('goes to the ends of the row, or of the sheet with Ctrl or Cmd', () => {
    expect(nextPosition('End', false, { ri: 1, ci: 0 }, rows, cols, 3)).toEqual({ ri: 1, ci: 2 });
    expect(nextPosition('Home', false, { ri: 1, ci: 2 }, rows, cols, 3)).toEqual({ ri: 1, ci: 0 });
    expect(nextPosition('End', true, { ri: 0, ci: 0 }, rows, cols, 3)).toEqual({ ri: 4, ci: 2 });
    expect(nextPosition('Home', true, { ri: 4, ci: 2 }, rows, cols, 3)).toEqual({ ri: 0, ci: 0 });
  });

  it('moves a page of rows, no further than the first or last row', () => {
    expect(nextPosition('PageDown', false, { ri: 0, ci: 0 }, rows, cols, 3)).toEqual({
      ri: 3,
      ci: 0,
    });
    expect(nextPosition('PageDown', false, { ri: 3, ci: 0 }, rows, cols, 3)).toEqual({
      ri: 4,
      ci: 0,
    });
    expect(nextPosition('PageUp', false, { ri: 4, ci: 0 }, rows, cols, 10)).toEqual({
      ri: 0,
      ci: 0,
    });
  });

  it('ignores other keys and empty sheets', () => {
    expect(isMoveKey('a')).toBe(false);
    expect(nextPosition('a', false, { ri: 0, ci: 0 }, rows, cols, 3)).toBeNull();
    expect(nextPosition('ArrowDown', false, { ri: 0, ci: 0 }, [], cols, 3)).toBeNull();
  });
});
