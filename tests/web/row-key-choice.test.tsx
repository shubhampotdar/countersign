// @vitest-environment jsdom
/**
 * "Match rows by…" (R3, E5) on a page that compares two versions of a workbook: someone who may
 * contribute to the workspace picks the column that keys a sheet's rows; it is kept with the file
 * for that sheet (named as the earlier version names it), and the comparison is asked for again.
 * Someone who may only read sees how the rows were matched, and no picker.
 */
import { fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import type { SheetModel } from '../../src/engine/browser';
import { App } from '../../src/web/App';
import { failing, fakeApi, type FakeAnswer, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import file1 from './fixtures/files-1.json';
import version14 from './fixtures/versions-14-view.json';
import { INSTANCE, PRIYA } from './instances';
import { until } from './page-clock';

const LATER = { ...version14.version, id: 14, number: 4 };
const EARLIER = { ...version14.version, id: 12, number: 2 };

function invoices(name: string): SheetModel {
  return {
    name,
    rowCount: 2,
    colCount: 2,
    cells: {
      '1:1': { r: 1, c: 1, value: 'Invoice No' },
      '1:2': { r: 1, c: 2, value: 'Amount' },
      '2:1': { r: 2, c: 1, value: 'INV-1' },
      '2:2': { r: 2, c: 2, value: 10 },
    },
  };
}

/** The engine's answer as it is today: rows matched by what they hold, no column offered. */
function comparedByContent(): unknown {
  const diff = diffWorkbooks(
    { sheets: [invoices('invoices')] },
    { sheets: [invoices('Invoices 2026')] },
  );
  return JSON.parse(JSON.stringify(diff));
}

/** The engine's answer for a sheet renamed from "invoices" to "Invoices 2026", keyable by A. */
function comparison(): unknown {
  const diff = diffWorkbooks(
    { sheets: [invoices('invoices')] },
    { sheets: [invoices('Invoices 2026')] },
  );
  // E5's field, ahead of the engine sending it
  const withKeyable = {
    by: 'content',
    uncertain: [],
    keyable: [{ column: 1, header: 'Invoice No', kind: 'text' }],
  };
  diff.sheets[0].rowMatching = withKeyable as unknown as (typeof diff.sheets)[0]['rowMatching'];
  return JSON.parse(JSON.stringify(diff));
}

const VIEWER_ACCESS = {
  role: 'viewer',
  actions: ['read'],
  refusals: { contribute: 'You are a viewer in this workspace.' },
};

function open(
  access: unknown = file1.access,
  saved: FakeAnswer = { rowKeys: [] },
  compared: () => unknown = comparison,
): FakeCall[] {
  const { calls } = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/me/notifications/unread-count': { unread: 0 },
    '/files/1': { ...file1, access, file: { ...file1.file, kind: 'xlsx' } },
    '/files/1/row-keys': saved,
    '/versions/14': LATER,
    '/versions/12': EARLIER,
    '/versions/12/compare/14': compared,
  });
  render(
    <MemoryRouter initialEntries={['/v/14?compare=12']}>
      <App />
    </MemoryRouter>,
  );
  return calls;
}

const comparisons = (calls: FakeCall[]): number =>
  calls.filter((c) => c.path === '/versions/12/compare/14').length;
const picker = (): HTMLSelectElement | null => screen.queryByLabelText('Match rows by');

describe('Match rows by… on a compared workbook', () => {
  it('keeps the column picked for the sheet as the earlier version names it, and compares again', async () => {
    const calls = open();
    await until(() => picker() !== null);
    expect(comparisons(calls)).toBe(1);
    fireEvent.change(picker() as HTMLSelectElement, { target: { value: '1' } });
    await until(() => comparisons(calls) === 2);
    const put = calls.find((c) => c.path === '/files/1/row-keys' && c.method === 'PUT');
    expect(put?.body).toEqual({ sheet: 'invoices', column: 1 });
  });

  it('says why the choice was not kept, in the server’s words, and compares nothing again', async () => {
    const calls = open(file1.access, failing(400, 'A workbook keeps at most 500 row keys.'));
    await until(() => picker() !== null);
    fireEvent.change(picker() as HTMLSelectElement, { target: { value: '1' } });
    await until(() => screen.queryByRole('alert') !== null);
    expect(screen.getByRole('alert').textContent).toBe(
      'The choice was not saved: A workbook keeps at most 500 row keys.',
    );
    expect(comparisons(calls)).toBe(1);
  });

  it('shows a key saved with the file that the comparison did not use, and lets it be cleared (nineteenth look, must 2)', async () => {
    // the comparison goes by what the engine reports; the key kept with the file is said beside it,
    // and stays in the picker so it can be cleared, even with no column that could key the rows
    let saved = [{ sheet: 'invoices', column: 1 }];
    const calls = open(file1.access, () => ({ rowKeys: saved }), comparedByContent);
    await until(() => (picker() as HTMLSelectElement | null)?.value === '1');
    expect(screen.getByTestId('row-matching').textContent).toBe(
      'Rows matched by what they hold. Column A is chosen for this sheet, but this comparison was made without it.',
    );
    saved = [];
    fireEvent.change(picker() as HTMLSelectElement, { target: { value: '' } });
    await until(() => comparisons(calls) === 2);
    const put = calls.find((c) => c.path === '/files/1/row-keys' && c.method === 'PUT');
    expect(put?.body).toEqual({ sheet: 'invoices', column: null });
    // read again: nothing is kept, so there is nothing left to choose or clear
    await until(() => picker() === null);
    expect(screen.getByTestId('row-matching').textContent).toBe('Rows matched by what they hold.');
  });

  it('is not offered to someone who may only read', async () => {
    open(VIEWER_ACCESS);
    await until(() => screen.queryByTestId('row-matching') !== null);
    expect(picker()).toBeNull();
  });
});
