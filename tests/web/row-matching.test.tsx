// @vitest-environment jsdom
/**
 * R3: the comparison says on the sheet how its rows were matched between the versions, and marks
 * the rows another matching would read as a different record. The engine's `rowMatching` is read
 * defensively: a comparison saved before it, or one that holds something else, says nothing.
 */
import { act, fireEvent, render, screen } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import type { AxisEntry, SheetDiff } from '../../src/engine/browser';
import { Grid } from '../../src/web/components/sheet-grid/Grid';
import { RowMatchingLine } from '../../src/web/components/xlsx-diff/RowMatchingLine';
import { rowMatchingOf } from '../../src/web/components/xlsx-diff/row-matching';
import { layOutGrids } from './grid-layout';
import { until } from './page-clock';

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
      keyable: [],
      keyNotUsed: null,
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

/** A sheet whose rows could be keyed by its invoice numbers or its customer names. */
const KEYABLE = [
  { column: 1, header: 'Invoice No', kind: 'text' },
  { column: 3, header: '', kind: 'number' },
];

describe('rows matched by a key column (E5)', () => {
  it('reads the key, the columns that could key the rows, and a named key not used', () => {
    expect(
      rowMatchingOf(
        sheetWith({
          by: 'key',
          uncertain: [],
          key: { column: 1, header: 'Invoice No', named: true },
          keyable: [
            ...KEYABLE,
            { column: 'B', header: 'x', kind: 'text' },
            { column: 4, header: 'y', kind: 'date' },
          ],
        }),
      ),
    ).toEqual({
      by: 'key',
      uncertain: [],
      key: { column: 1, header: 'Invoice No', named: true },
      keyable: KEYABLE,
      keyNotUsed: null,
    });
    expect(
      rowMatchingOf(
        sheetWith({
          by: 'content',
          uncertain: [],
          keyNotUsed: { column: 2, header: 'Customer', why: 'repeats' },
        }),
      )?.keyNotUsed,
    ).toEqual({ column: 2, header: 'Customer', why: 'repeats' });
  });

  it('says nothing for a key match that does not name its column', () => {
    expect(rowMatchingOf(sheetWith({ by: 'key', uncertain: [] }))).toBeNull();
  });

  it('names the column found to key the rows', () => {
    render(
      <RowMatchingLine
        sheet={sheetWith({
          by: 'key',
          uncertain: [],
          key: { column: 1, header: 'Invoice No', named: false },
        })}
      />,
    );
    expect(screen.getByTestId('row-matching').textContent).toBe(
      'Rows matched by Invoice No (column A): no value is in it twice.',
    );
  });

  it('names the column chosen for the sheet, by its letter when it has no heading', () => {
    render(
      <RowMatchingLine
        sheet={sheetWith({ by: 'key', uncertain: [], key: { column: 3, header: '', named: true } })}
      />,
    );
    expect(screen.getByTestId('row-matching').textContent).toBe(
      'Rows matched by column C, as chosen for this sheet.',
    );
  });

  it('says why a chosen column was not used', () => {
    render(
      <RowMatchingLine
        sheet={sheetWith({
          by: 'content',
          uncertain: [],
          keyNotUsed: { column: 2, header: 'Customer', why: 'repeats' },
        })}
      />,
    );
    expect(screen.getByTestId('row-matching').textContent).toBe(
      'Rows matched by what they hold. Customer (column B) was chosen to match rows, but a value is in it twice, so it was not used.',
    );
  });

  it('says so when a chosen column holds nothing in one of the versions', () => {
    render(
      <RowMatchingLine
        sheet={sheetWith({
          by: 'content',
          uncertain: [],
          keyNotUsed: { column: 2, header: 'Customer', why: 'missing' },
        })}
      />,
    );
    expect(screen.getByTestId('row-matching').textContent).toContain(
      'Customer (column B) was chosen to match rows, but one of the versions has nothing in it, so it was not used.',
    );
  });

  it('says so when no value of a chosen column is in both versions (every amount retyped)', () => {
    render(
      <RowMatchingLine
        sheet={sheetWith({
          by: 'content',
          uncertain: [],
          keyNotUsed: { column: 3, header: 'Amount', why: 'unmatched' },
        })}
      />,
    );
    expect(screen.getByTestId('row-matching').textContent).toContain(
      'Amount (column C) was chosen to match rows, but no value in it is in both versions, so it was not used.',
    );
  });

  it('says so when a chosen column holds formulas', () => {
    render(
      <RowMatchingLine
        sheet={sheetWith({
          by: 'content',
          uncertain: [],
          keyNotUsed: { column: 1, header: 'Ref', why: 'formulas' },
        })}
      />,
    );
    expect(screen.getByTestId('row-matching').textContent).toContain(
      'Ref (column A) was chosen to match rows, but its cells are formulas, so its values follow other cells, so it was not used.',
    );
  });

  it('says so when a chosen column numbers the rows (1, 2, 3…)', () => {
    render(
      <RowMatchingLine
        sheet={sheetWith({
          by: 'content',
          uncertain: [],
          keyNotUsed: { column: 1, header: 'No.', why: 'numbering' },
        })}
      />,
    );
    expect(screen.getByTestId('row-matching').textContent).toContain(
      'No. (column A) was chosen to match rows, but it numbers the rows, so it says where a row stands, not which record it is, so it was not used.',
    );
  });

  it('says so when a chosen column is empty on some rows', async () => {
    render(
      <RowMatchingLine
        sheet={sheetWith({
          by: 'content',
          uncertain: [],
          keyNotUsed: { column: 2, header: '', why: 'empty' },
        })}
      />,
    );
    expect(screen.getByTestId('row-matching').textContent).toContain(
      'Column B was chosen to match rows, but some rows have nothing in it, so it was not used.',
    );
  });
});

/** The picker's sheet: keyable by two columns, matched by the one named (null: none). */
const matched = (named: number | null): SheetDiff =>
  sheetWith({
    by: named === null ? 'content' : 'key',
    uncertain: [],
    keyable: KEYABLE,
    ...(named === null
      ? {}
      : { key: { column: named, header: named === 1 ? 'Invoice No' : '', named: true } }),
  });

const picker = (): HTMLSelectElement => screen.getByLabelText('Match rows by') as HTMLSelectElement;

describe('Match rows by…', () => {
  it('offers no column, or each column that could key them, the current one chosen', () => {
    render(<RowMatchingLine sheet={matched(1)} onPickKey={async () => undefined} />);
    const options = [...picker().options].map((o) => [o.value, o.textContent]);
    expect(options).toEqual([
      ['', 'No column chosen'],
      ['1', 'Invoice No (column A)'],
      ['3', 'Column C'],
    ]);
    expect(picker().value).toBe('1');
  });

  it('sends the column picked, or none to go back to what the rows hold', async () => {
    const picked: (number | null)[] = [];
    render(
      <RowMatchingLine
        sheet={matched(null)}
        onPickKey={async (column) => {
          picked.push(column);
        }}
      />,
    );
    fireEvent.change(picker(), { target: { value: '3' } });
    await until(() => !picker().disabled);
    fireEvent.change(picker(), { target: { value: '' } });
    await until(() => picked.length === 2);
    expect(picked).toEqual([3, null]);
  });

  it('is held while the choice is saved, and says so if it could not be', async () => {
    const saving: { fail?: (reason: Error) => void } = {};
    render(
      <RowMatchingLine
        sheet={matched(null)}
        onPickKey={() =>
          new Promise<void>((_, reject) => {
            saving.fail = reject;
          })
        }
      />,
    );
    fireEvent.change(picker(), { target: { value: '1' } });
    expect(picker().disabled).toBe(true);
    await act(async () => {
      saving.fail?.(new Error('The server could not be reached.'));
    });
    expect(picker().disabled).toBe(false);
    expect(picker().value).toBe('');
    expect(screen.getByRole('alert').textContent).toBe(
      'The choice was not saved: The server could not be reached.',
    );
  });

  it('is not offered where a choice cannot be kept, or there is nothing to choose', () => {
    render(<RowMatchingLine sheet={matched(null)} />);
    expect(screen.queryByLabelText('Match rows by')).toBeNull();
    render(
      <RowMatchingLine
        sheet={sheetWith({ by: 'content', uncertain: [] })}
        onPickKey={async () => undefined}
      />,
    );
    expect(screen.queryByLabelText('Match rows by')).toBeNull();
  });
});

/** Rows 1–4 of the earlier version: 1 and 2 kept, 3 and 4 shown removed, then two rows added. */
const REORDERED: AxisEntry[] = [
  same(1),
  same(2),
  { old: 3, new: null, status: 'deleted' },
  { old: 4, new: null, status: 'deleted' },
  { old: null, new: 3, status: 'inserted' },
  { old: null, new: 4, status: 'inserted' },
];
const LEASE_ID = { column: 1, header: 'Lease ID' };

describe('nineteenth look: the line claims no more than the matching did', () => {
  it('says rows shown as removed and added may be the same records, moved (must 1)', () => {
    const sheet = {
      ...sheetWith({ by: 'key', uncertain: [], key: { ...LEASE_ID, named: true } }),
      rows: REORDERED,
    } as SheetDiff;
    render(<RowMatchingLine sheet={sheet} />);
    const line = screen.getByTestId('row-matching');
    expect(line.textContent).toBe(
      'Rows matched by Lease ID (column A), as chosen for this sheet. Rows are matched keeping their order, so a row that changed place shows as removed where it was and added where it is now: the 2 rows removed and 2 added here may be the same records, moved, and an edit inside one is not listed as a change.',
    );
    expect(line.closest('.row-matching')?.classList.contains('warn')).toBe(true);
  });

  it('shows a saved key that could not be used, with no other column to offer, and lets it be cleared (must 2)', async () => {
    const picked: (number | null)[] = [];
    render(
      <RowMatchingLine
        sheet={sheetWith({
          by: 'content',
          uncertain: [],
          keyable: [],
          keyNotUsed: { ...LEASE_ID, why: 'repeats' },
        })}
        onPickKey={async (column) => {
          picked.push(column);
        }}
      />,
    );
    expect([...picker().options].map((o) => [o.value, o.textContent])).toEqual([
      ['', 'No column chosen'],
      ['1', 'Lease ID (column A): chosen, not used'],
    ]);
    expect(picker().value).toBe('1');
    fireEvent.change(picker(), { target: { value: '' } });
    await until(() => picked.length === 1);
    expect(picked).toEqual([null]);
  });

  it('shows the key saved with the file even when this comparison does not mention it', () => {
    render(
      <RowMatchingLine
        sheet={sheetWith({ by: 'content', uncertain: [], keyable: [] })}
        saved={3}
        onPickKey={async () => undefined}
      />,
    );
    expect(picker().value).toBe('3');
    expect(screen.getByTestId('row-matching').textContent).toContain(
      'Column C is chosen for this sheet, but this comparison was made without it.',
    );
  });

  it('says nothing is chosen while the app found the key itself, and offers no column twice (should 1)', () => {
    render(
      <RowMatchingLine
        sheet={sheetWith({
          by: 'key',
          uncertain: [],
          key: { ...LEASE_ID, named: false },
          keyable: [
            { ...LEASE_ID, kind: 'text' },
            { column: 3, header: '', kind: 'number' },
          ],
        })}
        saved={null}
        onPickKey={async () => undefined}
      />,
    );
    expect(picker().value).toBe('');
    expect([...picker().options].map((o) => o.textContent)).toEqual([
      'No column chosen',
      'Lease ID (column A)',
      'Column C',
    ]);
  });

  it('never offers as a key a column the comparison says pairs nothing, except as the one chosen', () => {
    render(
      <RowMatchingLine
        sheet={sheetWith({
          by: 'content',
          uncertain: [],
          keyable: [{ column: 3, header: 'Amount', kind: 'number' }],
          keyNotUsed: { column: 3, header: 'Amount', why: 'unmatched' },
        })}
        onPickKey={async () => undefined}
      />,
    );
    expect([...picker().options].map((o) => o.textContent)).toEqual([
      'No column chosen',
      'Amount (column C): chosen, not used',
    ]);
  });
});
