/**
 * A cell's own text colour under the diff's light highlights. A dark colour reads on any tint and
 * is kept, so the file looks as it does in Excel; a light one (a grey note, say) would fall below
 * AA on the tint, and the grid's own text colour is used instead.
 */
import { describe, expect, it } from 'vitest';
import { cellStyle } from '../../src/web/components/sheet-grid/cell-look';

const GREY = '#6B7280';
const DARK = '#1F2A44';

describe('a cell’s own text colour on a change highlight', () => {
  it.each([
    ['changed', true, false],
    ['in an inserted or deleted row', false, true],
  ])('%s: a light grey is dropped, a dark colour kept', (_, changed, tinted) => {
    expect(cellStyle({ color: GREY }, changed, tinted)?.color).toBeUndefined();
    expect(cellStyle({ color: DARK }, changed, tinted)?.color).toBe(DARK);
  });

  it('with no highlight, the cell keeps its colour as it is', () => {
    expect(cellStyle({ color: GREY }, false, false)).toEqual({ color: GREY });
  });

  it('a cell with its own fill keeps fill and text in a tinted row', () => {
    const own = { color: '#FFFFFF', background: '#1F2A44' };
    expect(cellStyle(own, false, true)).toEqual(own);
  });
});
