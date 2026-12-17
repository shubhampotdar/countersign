// @vitest-environment jsdom
/**
 * A change request's page open while a newer version of its draft is saved elsewhere (fifteenth
 * web look): the page loaded once and never heard of it, so the comparison went on showing the
 * older version for good. It now asks every half minute, and when the tab is shown again, which
 * version is the draft's newest (one version, which is cheap), and offers the newer one rather
 * than swapping it in under a person reading the changes.
 */
import { act, fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it, vi } from 'vitest';
import { App } from '../../src/web/App';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import { INSTANCE, PRIYA } from './instances';
import { passTime, passUntil, until } from './page-clock';

const NEWEST = '/drafts/5/versions?limit=1';
const versions = (head: typeof crFixture.head): unknown => ({
  items: [head],
  nextCursor: null,
  users: {},
});
const NEWER = { ...crFixture.head, id: 10, number: 2 };

/** The comparison of the draft's version `to` with its starting point; the page shows "refused". */
const comparisonTo = (to: typeof crFixture.head): unknown => ({
  kind: 'refused',
  fileKind: 'docx',
  refusal: { kind: 'too_large', message: `Version ${to.number} is too large to compare.` },
  from: crFixture.base,
  to,
  outputs: null,
  threads: [],
  threadsNextCursor: null,
  users: crFixture.users,
});

function open(
  at = '/cr/5',
  diff: (head: typeof crFixture.head) => unknown = comparisonTo,
): { calls: FakeCall[]; saveNewer: () => void } {
  vi.useFakeTimers();
  let head = crFixture.head;
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/change-requests/5': () => ({ ...crFixture, head }),
    '/change-requests/5/diff': () => diff(head),
    '/change-requests/5/reviews': { ok: true },
    '/change-requests/5/timeline': { items: [], nextCursor: null, users: {} },
    '/change-requests/5/threads': { items: [], nextCursor: null, users: {} },
    [NEWEST]: () => versions(head),
  });
  render(
    <MemoryRouter initialEntries={[at]}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  return { calls: api.calls, saveNewer: () => (head = NEWER) };
}

const asks = (calls: FakeCall[], path: string): number =>
  calls.filter((c) => c.path === path).length;

/** Approves from the page, and gives the version the approval named. */
async function approve(calls: FakeCall[]): Promise<unknown> {
  fireEvent.click(screen.getByTestId('approve'));
  fireEvent.click(await screen.findByTestId('submit-review'));
  await until(() => calls.some((c) => c.path === '/change-requests/5/reviews'));
  const sent = calls.find((c) => c.path === '/change-requests/5/reviews')?.body as
    { versionId: number } | undefined;
  return sent?.versionId;
}

describe('a newer version saved while the request is open', () => {
  it('is offered within half a minute, and shown on asking', async () => {
    const { calls, saveNewer } = open();
    await until(() => asks(calls, '/change-requests/5') === 1);
    saveNewer();
    await passUntil(() => screen.queryByTestId('newer-version') !== null, {
      stepMs: 1_000,
      steps: 31,
    });
    expect(screen.getByTestId('newer-version').textContent).toContain(
      'Version 2 of the draft was saved since this page was loaded.',
    );
    fireEvent.click(screen.getByRole('button', { name: 'Show it' }));
    await until(() => asks(calls, '/change-requests/5') === 2);
    await until(() => screen.queryByTestId('newer-version') === null);
  });

  it('is asked about when the tab is shown again, not only on the half minute', async () => {
    const { calls, saveNewer } = open();
    await until(() => asks(calls, '/change-requests/5') === 1);
    saveNewer();
    const before = asks(calls, NEWEST);
    act(() => {
      document.dispatchEvent(new Event('visibilitychange'));
    });
    await until(() => asks(calls, NEWEST) > before);
    await until(() => screen.queryByTestId('newer-version') !== null);
  });

  it('says nothing while the version shown is the newest', async () => {
    const { calls } = open();
    await until(() => asks(calls, '/change-requests/5') === 1);
    await passTime(31_000);
    await until(() => asks(calls, NEWEST) >= 1);
    expect(screen.queryByTestId('newer-version')).toBeNull();
  });

  it('shows the newer version’s comparison on asking, and an approval names it (sixteenth look, must 1)', async () => {
    const { calls, saveNewer } = open('/cr/5/changes');
    await until(() => screen.queryByTestId('changes-refused') !== null);
    expect(screen.getByTestId('changes-refused').textContent).toContain('Version 1 is');
    saveNewer();
    await passUntil(() => screen.queryByTestId('newer-version') !== null, {
      stepMs: 1_000,
      steps: 31,
    });
    fireEvent.click(screen.getByRole('button', { name: 'Show it' }));
    await until(() => asks(calls, '/change-requests/5/diff') === 2);
    await until(() =>
      (screen.queryByTestId('changes-refused')?.textContent ?? '').includes('Version 2 is'),
    );
    // the comparison on screen has the focus, so a reader is taken to what changed
    expect(screen.getByTestId('changes-shown').contains(document.activeElement)).toBe(true);
    expect(await approve(calls)).toBe(NEWER.id);
  });

  it('approves only the version whose comparison was on screen, even while the newer one is still coming', async () => {
    let held = false;
    const { calls, saveNewer } = open('/cr/5/changes', (head) =>
      held ? new Promise(() => undefined) : comparisonTo(head),
    );
    await until(() => screen.queryByTestId('changes-refused') !== null);
    saveNewer();
    held = true;
    await passUntil(() => screen.queryByTestId('newer-version') !== null, {
      stepMs: 1_000,
      steps: 31,
    });
    fireEvent.click(screen.getByRole('button', { name: 'Show it' }));
    await until(() => asks(calls, '/change-requests/5/diff') === 2);
    // the older comparison is not left on screen under the newer version's header
    await until(() => screen.queryByTestId('changes-refused') === null);
    // the server refuses an approval of a version that is not the newest: never one not seen
    expect(await approve(calls)).toBe(crFixture.head.id);
  });

  it('says a newer version politely, as it arrives', async () => {
    const { calls, saveNewer } = open();
    await until(() => asks(calls, '/change-requests/5') === 1);
    const region = document.querySelector('.newer-version-region') as HTMLElement;
    expect(region.getAttribute('aria-live')).toBe('polite');
    saveNewer();
    await passUntil(() => screen.queryByTestId('newer-version') !== null, {
      stepMs: 1_000,
      steps: 31,
    });
    expect(region.contains(screen.getByTestId('newer-version'))).toBe(true);
  });
});
