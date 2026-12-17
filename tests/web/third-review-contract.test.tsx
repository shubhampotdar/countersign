// @vitest-environment jsdom
/**
 * The server's answers from its third review, as the pages show them: whether each approval in an
 * evidence pack counted, a reopen refused because the draft has another request open, a merge
 * blocker that happens to say "conflict", a merged file still being checked (Merge waits and the
 * page asks again), and a review refused for coming too fast.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import type { ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it, vi } from 'vitest';
import type { ChangeRequestPageData, MergePreview } from '../../src/shared/api/change-requests';
import { App } from '../../src/web/App';
import { MergeBox } from '../../src/web/pages/change-request/merge-box/MergeBox';
import { ReviewModal } from '../../src/web/pages/change-request/ReviewModal';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import evidence from './fixtures/change-requests-20-evidence.json';
import { DEMO_INSTANCE, INSTANCE, PRIYA } from './instances';
import { forDecisions, type PreviewParts } from './merge-preview-answer';

const OWNER = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const CHECKING = 'Checking the merged file. Merging waits until this check is done.';

function inApp(path: string, answers: Record<string, unknown>): FakeCall[] {
  const api = fakeApi({ '/instance': INSTANCE, '/me': PRIYA, '/bootstrap': bootstrap, ...answers });
  render(
    <MemoryRouter initialEntries={[path]}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  return api.calls;
}

function shell(element: ReactElement): void {
  render(
    <MemoryRouter>
      <ToastProvider>{element}</ToastProvider>
    </MemoryRouter>,
  );
}

function previewOf(over: Partial<PreviewParts>): MergePreview {
  return forDecisions(
    {
      mainVersionId: 50,
      draftVersionId: 60,
      mainMoved: false,
      combineWords: null,
      checkingMergedFile: false,
      conflicts: [],
      unresolved: 0,
      stats: null,
      notCarried: null,
      impact: null,
      writer: null,
      interactions: null,
      blockers: [],
      approvals: 1,
      required: 1,
      rule: null,
      notices: [],
      ...over,
    },
    {},
  );
}

describe('an evidence pack’s approvals', () => {
  it('say when one did not count at the merge, and why', async () => {
    const REASON = 'Elena added a version to this draft, so their approval does not count.';
    const pack = {
      ...evidence,
      reviews: evidence.reviews.map((r) => ({
        ...r,
        countedAtMerge: false,
        notCountedReason: REASON,
      })),
    };
    fakeApi({
      '/instance': DEMO_INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      '/change-requests/20/evidence': pack,
    });
    render(
      <MemoryRouter initialEntries={['/cr/20/evidence']}>
        <App />
      </MemoryRouter>,
    );
    const row = (await screen.findAllByTestId('evidence-review'))[0];
    expect(row.textContent).toContain('did not count');
    expect(row.textContent).toContain(REASON);
  });
});

describe('reopening a change request', () => {
  it('refused because another is open on the draft: the server’s words, and the page loads again', async () => {
    const WORDS =
      'Another change request is open on this draft. Close it before reopening this one.';
    fakeApi({
      '/change-requests/5/reopen': failing(409, WORDS, {
        code: 'conflict',
        reason: 'already_exists',
      }),
    });
    const reload = vi.fn();
    const data = {
      ...crFixture,
      cr: { ...crFixture.cr, status: 'closed' },
      access: OWNER,
    } as unknown as ChangeRequestPageData;
    shell(<MergeBox data={data} reload={reload} />);
    fireEvent.click(screen.getByRole('button', { name: /Reopen/ }));
    expect(await screen.findByText(WORDS)).toBeTruthy();
    await waitFor(() => expect(reload).toHaveBeenCalled());
  });
});

describe('a merge blocker that says “conflict”', () => {
  it('is shown and holds the merge', async () => {
    const BLOCKER = 'The check “Conflict register” failed when merged: 2 rows differ.';
    inApp('/cr/5/merge', {
      '/change-requests/5': { ...crFixture, access: OWNER },
      '/change-requests/5/merge-preview': previewOf({ blockers: [BLOCKER] }),
    });
    expect(await screen.findByText(BLOCKER, { exact: false })).toBeTruthy();
    expect(screen.getByTestId('complete-merge').getAttribute('aria-disabled')).toBe('true');
  });
});

describe('a merged file still being checked', () => {
  it('holds Merge on the merge page and asks again until the check is done', async () => {
    let asked = 0;
    const calls = inApp('/cr/5/merge', {
      '/change-requests/5': { ...crFixture, access: OWNER },
      '/change-requests/5/merge-preview': () => {
        asked += 1;
        return asked === 1
          ? previewOf({ checkingMergedFile: true, blockers: [CHECKING] })
          : previewOf({});
      },
    });
    expect(await screen.findByText(CHECKING, { exact: false })).toBeTruthy();
    expect(screen.getByTestId('complete-merge').getAttribute('aria-disabled')).toBe('true');
    await waitFor(() =>
      expect(screen.getByTestId('complete-merge').getAttribute('aria-disabled')).toBeNull(),
    );
    expect(calls.filter((c) => c.path === '/change-requests/5/merge-preview').length).toBe(2);
  });

  it('holds Merge on the change request and loads it again until the check is done', async () => {
    let asked = 0;
    const calls = inApp('/cr/5', {
      '/change-requests/5': () => {
        asked += 1;
        return asked === 1
          ? {
              ...crFixture,
              access: OWNER,
              checkingMergedFile: true,
              blockers: [CHECKING],
            }
          : { ...crFixture, access: OWNER, blockers: [] };
      },
      '/change-requests/5/timeline': { items: [], nextCursor: null, users: {} },
      '/change-requests/5/threads': { items: [], nextCursor: null, users: {} },
    });
    expect(await screen.findByText(CHECKING, { exact: false })).toBeTruthy();
    await waitFor(() =>
      expect(calls.filter((c) => c.path === '/change-requests/5').length).toBeGreaterThanOrEqual(2),
    );
    await waitFor(() => expect(screen.queryByText(CHECKING, { exact: false })).toBeNull());
  });
});

describe('a review refused for coming too fast', () => {
  it('says so in the dialog and holds the button until the time given', async () => {
    const WORDS = 'Too many reviews. Try again in 3 minutes.';
    fakeApi({
      '/change-requests/5/reviews': () =>
        Response.json(
          { error: WORDS, code: 'rate_limited' },
          { status: 429, headers: { 'retry-after': '180' } },
        ),
    });
    shell(
      <ReviewModal
        crId={5}
        versionId={41}
        initial="approved"
        onClose={() => undefined}
        onDone={() => undefined}
      />,
    );
    fireEvent.click(screen.getByTestId('submit-review'));
    const dialog = screen.getByRole('dialog');
    expect(await within(dialog).findByText(WORDS, { exact: false })).toBeTruthy();
    expect(within(dialog).getByText(/You can review again at/)).toBeTruthy();
    expect((screen.getByTestId('submit-review') as HTMLButtonElement).disabled).toBe(true);
  });
});
