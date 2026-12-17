// @vitest-environment jsdom
/**
 * R3: the comparison says on the sheet how its rows were matched between the versions, and marks
 * the rows another matching would read as a different record. The engine's `rowMatching` is read
 * defensively: a comparison saved before it, or one that holds something else, says nothing.
 */
import { render, screen } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import type { AxisEntry, SheetDiff } from '../../src/engine/browser';
import { Grid } from '../../src/web/components/sheet-grid/Grid';
import { RowMatchingLine } from '../../src/web/components/xlsx-diff/RowMatchingLine';
import { rowMatchingOf } from '../../src/web/components/xlsx-diff/row-matching';
import { layOutGrids } from './grid-layout';

const same = (n: number): AxisEntry => ({ old: n, new: n, status: 'same' });
const rows = Array.from({ length: 6 }, (_, i) => same(i + 1));
const cols = [same(1), same(2)];

function sheetWith(rowMatching: unknown): SheetDiff {
  return {
    status: 'modified',
    oldName: 'Invoices',
    newName: 'Invoices',
    rows,
    cols,
    changes: [],
    runs: [],
    structural: [],
    counts: { edited: 0, recalculated: 0, inserted: 0, deleted: 0 },
    ...(rowMatching === undefined ? {} : { rowMatching }),
  } as unknown as SheetDiff;
}

layOutGrids({ viewPx: 400, rows: rows.length });

describe('reading how rows were matched', () => {
  it('reads the engine’s field', () => {
    expect(rowMatchingOf(sheetWith({ by: 'content', uncertain: [4, 2, 4] }))).toEqual({
      by: 'content',
      uncertain: [2, 4],
    });
  });

  it('says nothing for a comparison saved before it, or one that holds something else', () => {
    expect(rowMatchingOf(sheetWith(undefined))).toBeNull();
    expect(rowMatchingOf(sheetWith({ by: 'guess', uncertain: [] }))).toBeNull();
    expect(rowMatchingOf(sheetWith({ by: 'content', uncertain: ['2'] }))).toBeNull();
  });

  it('says nothing on a sheet added or removed: there is nothing to match', () => {
    const added = { ...sheetWith({ by: 'content', uncertain: [] }), status: 'added' as const };
    expect(rowMatchingOf(added)).toBeNull();
  });
});

describe('the line under the sheet’s name', () => {
  it('says the rows were matched by content', () => {
    render(<RowMatchingLine sheet={sheetWith({ by: 'content', uncertain: [] })} />);
    expect(screen.getByTestId('row-matching').textContent).toBe('Rows matched by what they hold.');
  });

  it('counts the rows that could be read another way, and says where they are marked', () => {
    render(<RowMatchingLine sheet={sheetWith({ by: 'content', uncertain: [2, 4] })} />);
    expect(screen.getByTestId('row-matching').textContent).toBe(
      'Rows matched by what they hold. 2 rows could also be matched another way: they are marked “?” beside their number. Check those changes against the earlier version.',
    );
  });

  it('warns when some rows were matched by position', () => {
    render(<RowMatchingLine sheet={sheetWith({ by: 'position', uncertain: [] })} />);
    expect(screen.getByTestId('row-matching').textContent).toBe(
      'Some rows were matched by their place on the sheet, not by what they hold: comparing them all would take too long. A change listed here may compare two rows that do not belong together.',
    );
  });

  it('is absent when the comparison does not say', () => {
    render(<RowMatchingLine sheet={sheetWith(undefined)} />);
    expect(screen.queryByTestId('row-matching')).toBeNull();
  });
});

describe('the rows marked on the grid', () => {
  it('marks a row matched uncertainly, by its earlier number, in words a screen reader reads', () => {
    render(<Grid rows={rows} cols={cols} uncertainRows={new Set([2])} />);
    const headers = [...document.querySelectorAll('tbody th.rh')];
    const marked = headers.filter((th) => th.classList.contains('uncertain'));
    expect(marked.map((th) => th.textContent)).toEqual(['2? (could be matched another way)']);
  });
});
