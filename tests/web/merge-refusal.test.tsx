// @vitest-environment jsdom
/**
 * A read never fails because an act would be refused. When the merge of an open request cannot be
 * worked out (over the merge budget, a file the engine refuses, work that stopped), the request's
 * page still loads, with the reason beside where Merge would be and Merge not offered; when the
 * draft cannot even be compared, the Changes tab says so in place of the comparison. The merge
 * page, whose preview is refused as too large (413), says so too, with the way back, and no retry.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { ChangeRequestPageData } from '../../src/shared/api/change-requests';
import type { Refusal } from '../../src/shared/api/records';
import { App } from '../../src/web/App';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import filePage from './fixtures/files-1.json';
import workspacePage from './fixtures/workspaces-1.json';
import { INSTANCE, PRIYA } from './instances';

const OWNER = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
/** the engine's sentence for a merge over its budget (MergeBudgetError) */
const TOO_LARGE =
  'These workbooks are too large to merge at once (310,000 cells; the limit is 300,000). They can still be compared and reviewed; split the change into smaller drafts to merge it.';
const UNREADABLE = 'The draft’s file could not be read to merge it: upload it again from Excel.';
const NOT_CHECKED = 'Working out the merge took too long and was stopped. Ask again to try again.';

function openAt(at: string, answers: Record<string, unknown>): FakeCall[] {
  const api = fakeApi({ '/instance': INSTANCE, '/me': PRIYA, '/bootstrap': bootstrap, ...answers });
  render(
    <MemoryRouter initialEntries={[at]}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  return api.calls;
}

/** The request's page when its merge could not be worked out. */
function refusedPage(refusal: Refusal): ChangeRequestPageData {
  return {
    ...(crFixture as unknown as ChangeRequestPageData),
    access: OWNER as ChangeRequestPageData['access'],
    mergeRefusal: refusal,
    blockers: [refusal.message],
    merge: { mainMoved: true, conflicts: 0, mainVersionsSince: 1 },
    writerPlan: null,
    interactions: null,
  };
}

/** work that ran out of time: asking again starts it again */
const TIMED_OUT =
  'This ran out of time: the server stops any one task after 120 seconds, and it may have been busy. Ask again to try again.';

const REFUSALS: { refusal: Refusal; askAgain: boolean }[] = [
  { refusal: { kind: 'too_large', message: TOO_LARGE }, askAgain: false },
  { refusal: { kind: 'unreadable', message: UNREADABLE }, askAgain: false },
  { refusal: { kind: 'not_checked', message: NOT_CHECKED }, askAgain: true },
  { refusal: { kind: 'timed_out', message: TIMED_OUT }, askAgain: true },
];

describe('the request’s page when its merge cannot be worked out', () => {
  it.each(REFUSALS.map((r) => ({ ...r, kind: r.refusal.kind })))(
    '$kind: the page loads, the reason is beside where Merge would be, and Merge is not offered',
    async ({ refusal, askAgain }) => {
      openAt('/cr/5', { '/change-requests/5': refusedPage(refusal) });
      const said = await screen.findByTestId('merge-refusal');
      expect(said.textContent).toContain(refusal.message);
      expect(screen.getByTestId('summary-card')).toBeTruthy();
      expect(screen.queryByTestId('merge-button')).toBeNull();
      expect(screen.queryByTestId('resolve-conflicts')).toBeNull();
      // said once, not again as one of the other blockers
      expect(screen.getByTestId('merge-box').textContent?.split(refusal.message)).toHaveLength(2);
      // work that stopped may finish if asked again; the others would be refused the same
      expect(screen.queryByTestId('merge-ask-again') !== null).toBe(askAgain);
    },
  );
});

describe('a draft that could not be compared', () => {
  const page: ChangeRequestPageData = {
    ...refusedPage({ kind: 'too_large', message: TOO_LARGE }),
    summary: TOO_LARGE,
    counts: null,
    changesRefusal: { kind: 'too_large', message: TOO_LARGE },
  };

  it('the request’s page loads with the reason as its summary, and no counts', async () => {
    openAt('/cr/5', { '/change-requests/5': page });
    const card = await screen.findByTestId('summary-card');
    expect(card.textContent).toContain(TOO_LARGE);
    expect(card.querySelector('.stat-grid')).toBeNull();
    expect(screen.getByTestId('tab-changes').querySelector('.count')).toBeNull();
  });

  it('the Changes tab says why in place of the comparison', async () => {
    openAt('/cr/5/changes', {
      '/change-requests/5': page,
      '/change-requests/5/diff': {
        kind: 'refused',
        fileKind: 'docx',
        refusal: { kind: 'too_large', message: TOO_LARGE },
        from: crFixture.base,
        to: crFixture.head,
        outputs: null,
        threads: [],
        threadsNextCursor: null,
        rowKeys: [],
        rowKeysFixed: false,
        users: crFixture.users,
      },
    });
    const said = await screen.findByTestId('changes-refused');
    expect(said.textContent).toContain(TOO_LARGE);
  });
});

describe('the merge page for files too large to merge at once', () => {
  it('says why in the server’s words, links back to the changes, and offers no merge or retry', async () => {
    openAt('/cr/5/merge', {
      '/change-requests/5': { ...crFixture, access: OWNER },
      '/change-requests/5/merge-preview': failing(413, TOO_LARGE, { code: 'too_large' }),
    });
    const said = await screen.findByTestId('merge-too-large');
    expect(said.textContent).toContain(TOO_LARGE);
    expect(screen.getByRole('link', { name: /changes/i }).getAttribute('href')).toBe('/cr/5');
    expect(screen.queryByTestId('complete-merge')).toBeNull();
    expect(screen.queryByRole('button', { name: /try again/i })).toBeNull();
  });
});

/** the server's words for something it could not read within its limits */
const NOT_READ =
  'Main is larger than this server’s limits allow now (600,000 cells; the limit is 500,000).';
const NOT_READ_REFUSAL: Refusal = { kind: 'too_large', message: NOT_READ };

describe('key outputs that could not be read', () => {
  it('the file page says why where they would be, and offers nothing that acts on them', async () => {
    openAt('/f/1', {
      '/files/1': {
        ...filePage,
        access: OWNER,
        keyOutputs: [],
        keyOutputsRefusal: NOT_READ_REFUSAL,
      },
    });
    const tab = await screen.findByTestId('tab-outputs');
    // not “0”: there may be some
    expect(tab.querySelector('.count')).toBeNull();
    fireEvent.click(tab);
    const said = await screen.findByTestId('outputs-refused');
    expect(said.textContent).toContain(NOT_READ);
    expect(screen.queryByText('No key outputs yet.')).toBeNull();
    expect(screen.queryByText(/Make this a key output/)).toBeNull();
    expect(screen.queryByRole('button', { name: /remove/i })).toBeNull();
  });
});

describe('a change that could not be compared, in lists', () => {
  it('the file’s version history says why, not as if nothing changed', async () => {
    const versions = filePage.versions.map((v, i) =>
      i === 0 && v.changes
        ? {
            ...v,
            changes: { ...v.changes, counts: null, summary: NOT_READ, refusal: NOT_READ_REFUSAL },
          }
        : v,
    );
    openAt('/f/1', { '/files/1': { ...filePage, versions } });
    fireEvent.click(await screen.findByTestId('tab-history'));
    const said = await screen.findByTestId('version-refused');
    expect(said.textContent).toContain(NOT_READ);
  });

  it('the workspace’s requests say why, not as if nothing changed', async () => {
    const requests = workspacePage.requests.map((r) => ({
      ...r,
      diff: { ...r.diff, counts: null, summary: NOT_READ, refusal: NOT_READ_REFUSAL },
    }));
    openAt('/w/1?status=open', { '/workspaces/1': { ...workspacePage, requests } });
    const said = await screen.findAllByTestId('row-refused');
    expect(said[0]?.textContent).toContain(NOT_READ);
  });
});

/**
 * Counts stored by the comparison before it changed (another way of counting): shown, with the
 * line that says so, rather than an empty row, until the comparison is made again.
 */
describe('counts from before the comparison changed, in lists (sixteenth look)', () => {
  const EARLIER = 'Counted before the comparison changed. Open it to compare again.';
  const earlier = { kind: 'not_checked', message: EARLIER } as const;

  it('the file’s version history shows them, and says they are earlier', async () => {
    const versions = filePage.versions.map((v, i) =>
      i === 0 && v.changes
        ? { ...v, changes: { ...v.changes, refusal: earlier, earlier: true } }
        : v,
    );
    openAt('/f/1', { '/files/1': { ...filePage, versions } });
    fireEvent.click(await screen.findByTestId('tab-history'));
    const row = (await screen.findByTestId('version-refused')).closest(
      '[data-testid="version-row"]',
    ) as HTMLElement;
    expect(within(row).getByTestId('version-refused').textContent).toBe(EARLIER);
    expect(within(row).queryByTestId('version-kinds')).not.toBeNull();
  });

  it('the workspace’s requests show them, and say they are earlier', async () => {
    const requests = workspacePage.requests.map((r) => ({
      ...r,
      diff: { ...r.diff, refusal: earlier, earlier: true },
    }));
    openAt('/w/1?status=open', { '/workspaces/1': { ...workspacePage, requests } });
    const said = await screen.findAllByTestId('row-refused');
    expect(said[0]?.textContent).toBe(EARLIER);
    const row = said[0]?.closest('[data-testid="request-row"]') as HTMLElement;
    expect(within(row).queryByTestId('row-kinds')).not.toBeNull();
  });
});

/**
 * A refusal the server remembers for a while: work that stopped (`not_checked`) is answered the
 * same for a minute, so asking again says so (Cache-Control: no-cache), and the server tries now.
 */
describe.each([
  ['not_checked', NOT_CHECKED],
  ['timed_out', TIMED_OUT],
] as const)('asking again after work that stopped (%s)', (kind, message) => {
  const NOT_CHECKED_REFUSAL: Refusal = { kind, message };

  it('on the request’s page, asks the server to try now, not to answer what it remembers', async () => {
    const calls = openAt('/cr/5', { '/change-requests/5': refusedPage(NOT_CHECKED_REFUSAL) });
    fireEvent.click(await screen.findByTestId('merge-ask-again'));
    await waitFor(() =>
      expect(
        calls.filter(
          (c) => c.path === '/change-requests/5' && c.headers['cache-control'] === 'no-cache',
        ),
      ).toHaveLength(1),
    );
    // the first load did not ask for that
    expect(
      calls.find((c) => c.path === '/change-requests/5')?.headers['cache-control'],
    ).toBeUndefined();
  });

  it('on the Changes tab, offers to ask again, the same way', async () => {
    const calls = openAt('/cr/5/changes', {
      '/change-requests/5': { ...crFixture, access: OWNER },
      '/change-requests/5/diff': {
        kind: 'refused',
        fileKind: 'docx',
        refusal: NOT_CHECKED_REFUSAL,
        from: crFixture.base,
        to: crFixture.head,
        outputs: null,
        threads: [],
        threadsNextCursor: null,
        rowKeys: [],
        rowKeysFixed: false,
        users: crFixture.users,
      },
    });
    fireEvent.click(await screen.findByTestId('changes-ask-again'));
    await waitFor(() =>
      expect(
        calls.some(
          (c) => c.path === '/change-requests/5/diff' && c.headers['cache-control'] === 'no-cache',
        ),
      ).toBe(true),
    );
  });

  it.each([
    ['too_large', TOO_LARGE],
    ['unreadable', UNREADABLE],
  ] as const)(
    'on the Changes tab, %s offers no asking again: it would be refused the same',
    async (otherKind, words) => {
      openAt('/cr/5/changes', {
        '/change-requests/5': { ...crFixture, access: OWNER },
        '/change-requests/5/diff': {
          kind: 'refused',
          fileKind: 'docx',
          refusal: { kind: otherKind, message: words },
          from: crFixture.base,
          to: crFixture.head,
          outputs: null,
          threads: [],
          threadsNextCursor: null,
          rowKeys: [],
          rowKeysFixed: false,
          users: crFixture.users,
        },
      });
      await screen.findByTestId('changes-refused');
      expect(screen.queryByTestId('changes-ask-again')).toBeNull();
    },
  );
});
