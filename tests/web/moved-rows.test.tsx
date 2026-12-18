// @vitest-environment jsdom
/**
 * A record that changed place on a sheet (the engine's `movedRows`, nineteenth look must 1): the
 * engine still lists it as removed where it was and added where it is, and counts it so; the page
 * pairs the two. The line says how many rows moved and how many of them were edited, each of the
 * two entries says where the row went or came from and what changed in it, and cell details show
 * a moved row's cells before and after, so an edited rent is a change, not hidden in a new row.
 */
import { fireEvent, render, screen, within } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import type { SheetDiff, SheetModel } from '../../src/engine/browser';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { WorkbookDiff } from '../../src/shared/api/engine';
import { movedRowsOf } from '../../src/web/components/xlsx-diff/row-matching';
import { XlsxDiffView } from '../../src/web/components/xlsx-diff/XlsxDiffView';
import { drawnCell, layOutGrids } from './grid-layout';
import { until } from './page-clock';

function leases(rows: [string, number, string][]): SheetModel {
  const cells: SheetModel['cells'] = {
    '1:1': { r: 1, c: 1, value: 'Lease ID' },
    '1:2': { r: 1, c: 2, value: 'Rent' },
    '1:3': { r: 1, c: 3, value: 'Tenant' },
  };
  rows.forEach(([id, rent, tenant], i) => {
    const r = i + 2;
    cells[`${r}:1`] = { r, c: 1, value: id, text: id };
    cells[`${r}:2`] = { r, c: 2, value: rent, text: String(rent) };
    cells[`${r}:3`] = { r, c: 3, value: tenant, text: tenant };
  });
  return { name: 'Leases', rowCount: rows.length + 1, colCount: 3, cells };
}

/** Four leases put in reverse order, L-2's rent edited, keyed by Lease ID: the engine's own answer. */
const BEFORE = {
  sheets: [
    leases([
      ['L-1', 1000, 'Acme'],
      ['L-2', 2000, 'Brightline'],
      ['L-3', 3000, 'Cobalt'],
      ['L-4', 4000, 'Dune'],
    ]),
  ],
};
const AFTER = {
  sheets: [
    leases([
      ['L-4', 4000, 'Dune'],
      ['L-3', 3000, 'Cobalt'],
      ['L-2', 2100, 'Brightline'],
      ['L-1', 1000, 'Acme'],
    ]),
  ],
};
// read as the page would get it from the server
const DIFF = WorkbookDiff.parse(
  diffWorkbooks(BEFORE, AFTER, undefined, { rowKeys: [{ sheet: 'Leases', column: 1 }] }),
);

layOutGrids({ viewPx: 400, rows: 6 });

describe('reading the moves', () => {
  it('reads the engine’s field, and drops what it cannot trust', () => {
    expect(movedRowsOf(DIFF.sheets[0]).map((m) => [m.from, m.to, m.edited])).toEqual([
      [2, 5, false],
      [3, 4, true],
      [4, 3, false],
    ]);
    const odd = {
      ...DIFF.sheets[0],
      movedRows: [
        { from: 2, to: 5, edited: false },
        { from: 2, to: 6, edited: false }, // the same row moved twice: neither is trusted
        { from: 0, to: 3, edited: false },
        { from: 7, to: 8, edited: 'yes' },
        {
          from: 9,
          to: 9,
          edited: true,
          differing: [{ column: 2, header: 'Rent' }, { column: 'B' }],
        },
      ],
    } as unknown as SheetDiff;
    expect(movedRowsOf(odd)).toEqual([
      { from: 9, to: 9, edited: true, differing: [{ column: 2, header: 'Rent' }] },
    ]);
    expect(movedRowsOf({ ...DIFF.sheets[0], movedRows: undefined } as SheetDiff)).toEqual([]);
  });
});

describe('rows that moved', () => {
  it('are counted on the line, with how many were edited', () => {
    render(<XlsxDiffView diff={DIFF} before={BEFORE} after={AFTER} />);
    expect(screen.getByTestId('row-matching').textContent).toBe(
      'Rows matched by Lease ID (column A), as chosen for this sheet. 3 rows moved, 1 of them edited: each is shown as removed where it was and added where it is now, marked “moved” in the list of changes.',
    );
  });

  it('say where each went, and what changed in it', () => {
    render(<XlsxDiffView diff={DIFF} before={BEFORE} after={AFTER} />);
    const moves = screen.getAllByTestId('moved-row').map((m) => m.textContent);
    expect(moves).toEqual([
      'Moved to row 5',
      'Moved to row 4, edited: Rent (column B)',
      'Moved to row 3',
      'Moved here from row 4',
      'Moved here from row 3, edited: Rent (column B)',
      'Moved here from row 2',
    ]);
  });

  it('show a moved row’s cell before and after in cell details', async () => {
    render(<XlsxDiffView diff={DIFF} before={BEFORE} after={AFTER} />);
    fireEvent.click(drawnCell(4, 2));
    await until(() => screen.queryByTestId('inspector') !== null);
    const inspector = screen.getByTestId('inspector');
    expect(within(inspector).getByTestId('cell-moved').textContent).toBe('Moved from row 3.');
    expect(within(screen.getByTestId('cell-before')).getByTestId('cell-value').textContent).toBe(
      '2000',
    );
    expect(within(screen.getByTestId('cell-after')).getByTestId('cell-value').textContent).toBe(
      '2100',
    );
  });
});
