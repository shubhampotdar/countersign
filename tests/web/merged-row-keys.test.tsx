// @vitest-environment jsdom
/**
 * A merged request's comparison is made with the keys its merge went by, whatever the file's are
 * now (nineteenth look, should 2; `rowKeysFixed`): its Changes tab offers no "Match rows by…",
 * since a choice would change nothing there. An open request's offers it, as a version page does.
 */
import { render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { SheetModel } from '../../src/engine/browser';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { App } from '../../src/web/App';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import file1 from './fixtures/files-1.json';
import { INSTANCE, PRIYA } from './instances';
import { until } from './page-clock';

function invoices(amount: number): SheetModel {
  return {
    name: 'Invoices',
    rowCount: 2,
    colCount: 2,
    cells: {
      '1:1': { r: 1, c: 1, value: 'Invoice No' },
      '1:2': { r: 1, c: 2, value: 'Amount' },
      '2:1': { r: 2, c: 1, value: 'INV-1' },
      '2:2': { r: 2, c: 2, value: amount },
    },
  };
}

/** The request's comparison: matched by the key named, column A, as its merge or the file has it. */
function comparison(fixed: boolean): unknown {
  const diff = diffWorkbooks({ sheets: [invoices(10)] }, { sheets: [invoices(12)] });
  diff.sheets[0].rowMatching = {
    by: 'key',
    uncertain: [],
    key: { column: 1, header: 'Invoice No', named: true },
    keyable: [{ column: 1, header: 'Invoice No', kind: 'text' }],
    keyNotUsed: null,
  } as unknown as (typeof diff.sheets)[0]['rowMatching'];
  return {
    kind: 'xlsx',
    diff: JSON.parse(JSON.stringify(diff)),
    from: crFixture.base,
    to: crFixture.head,
    rowKeys: [{ sheet: 'Invoices', column: 1 }],
    rowKeysFixed: fixed,
    outputs: [],
    threads: [],
    threadsNextCursor: null,
    users: crFixture.users,
  };
}

function open(fixed: boolean): void {
  fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/me/notifications/unread-count': { unread: 0 },
    '/change-requests/5': crFixture,
    '/change-requests/5/diff': comparison(fixed),
    '/change-requests/5/threads': { items: [], nextCursor: null, users: {} },
    [`/files/${crFixture.base.fileId}`]: { ...file1, file: { ...file1.file, kind: 'xlsx' } },
    [`/files/${crFixture.base.fileId}/row-keys`]: { rowKeys: [{ sheet: 'Invoices', column: 1 }] },
    '/drafts/5/versions?limit=1': { items: [crFixture.head], nextCursor: null, users: {} },
  });
  render(
    <MemoryRouter initialEntries={['/cr/5/changes']}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
}

const picker = (): HTMLElement | null => screen.queryByLabelText('Match rows by');

describe('the key on a request’s Changes tab', () => {
  it('can be changed while the request is open', async () => {
    open(false);
    await until(() => picker() !== null);
  });

  it('is the merge’s on a merged request, with nothing to change', async () => {
    open(true);
    await until(() => screen.queryByTestId('row-matching') !== null);
    expect(screen.getByTestId('row-matching').textContent).toBe(
      'Rows matched by Invoice No (column A), as chosen for this sheet.',
    );
    expect(picker()).toBeNull();
  });
});
