// @vitest-environment jsdom
/**
 * The answers a busy, limited or misaddressed server gives, said plainly: when to try again (from
 * Retry-After), what was too large, which address is wrong, and a merge whose Main moved on.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { ChangeRequestPageData, MergePreview } from '../../src/shared/api/change-requests';
import { App } from '../../src/web/App';
import { ApiError, request } from '../../src/web/api/client';
import { ErrorState } from '../../src/web/components/states';
import { OpenMergeBox } from '../../src/web/pages/change-request/merge-box/OpenMergeBox';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import { INSTANCE, PRIYA } from './instances';
import { forDecisions } from './merge-preview-answer';

const OWNER = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};

/** What `request` throws for `answer`. */
async function failureOf(answer: () => Response): Promise<ApiError> {
  fakeApi({ '/me': answer });
  const error = await request('/me').then(
    () => null,
    (e: unknown) => e,
  );
  if (!(error instanceof ApiError)) throw new Error('expected an ApiError');
  return error;
}

const page =
  (status: number, headers: Record<string, string> = {}) =>
  (): Response =>
    new Response('<html><body>nginx</body></html>', {
      status,
      headers: { 'content-type': 'text/html', ...headers },
    });

describe('a server that cannot take the request now', () => {
  it('keeps its own words and when to try again (429)', async () => {
    const error = await failureOf(() =>
      Response.json(
        { error: 'Too many workspaces made. Try again in 5 minutes.', code: 'rate_limited' },
        { status: 429, headers: { 'retry-after': '300' } },
      ),
    );
    expect(error.message).toBe('Too many workspaces made. Try again in 5 minutes.');
    expect(error.retryAfterSeconds).toBe(300);
  });

  it('says when to try again when only Retry-After says it (503)', async () => {
    const error = await failureOf(page(503, { 'retry-after': '30' }));
    expect(error.message).toBe('The server is busy. Try again in 30 seconds.');
  });

  it('says when to try again in minutes for a long wait (429)', async () => {
    const error = await failureOf(page(429, { 'retry-after': '125' }));
    expect(error.message).toBe('Too many requests for now. Try again in 3 minutes.');
  });

  it('says a request was too large even when a proxy refused it (413)', async () => {
    const error = await failureOf(page(413));
    expect(error.message).toBe(
      'This is more than the server accepts at once. A smaller file, or fewer changes at a time, will go through.',
    );
  });

  it('says the app was opened at an address the server does not answer to (421)', async () => {
    const error = await failureOf(
      () => new Response('This server does not answer to that host name.', { status: 421 }),
    );
    expect(error.message).toBe(
      'This server does not answer to the address the app was opened at. Open it at the address your administrator gave you.',
    );
  });
});

describe('merging when Main has changed', () => {
  it('says why and loads the request again, to compare with the new Main', async () => {
    let reloads = 0;
    fakeApi({
      '/change-requests/5/merge': failing(
        409,
        'Main has changed since this merge was prepared: another change was merged into this file. Look at the change request again and merge.',
        { code: 'conflict' },
      ),
    });
    const data = {
      ...crFixture,
      merge: { ...crFixture.merge, mainMoved: false, conflicts: 0 }, // merged from the box itself
      blockers: [],
      access: OWNER,
    } as unknown as ChangeRequestPageData;
    render(
      <MemoryRouter>
        <ToastProvider>
          <OpenMergeBox data={data} reload={() => (reloads += 1)} />
        </ToastProvider>
      </MemoryRouter>,
    );
    fireEvent.click(screen.getByTestId('merge-button'));
    expect(await screen.findByText(/Main has changed since this merge was prepared/)).toBeTruthy();
    await waitFor(() => expect(reloads).toBe(1));
  });
});

const MOVED =
  'Main has changed since this merge was prepared: another change was merged into this file. Look at the change request again and merge.';

/** The merge page, its merge answered with `answer`; resolves once the merge was asked for. */
const previews = (calls: FakeCall[]): number =>
  calls.filter((c) => c.path === '/change-requests/5/merge-preview').length;

async function mergeRefused(answer: () => Response): Promise<FakeCall[]> {
  const preview: MergePreview = forDecisions(
    {
      mainVersionId: 50,
      draftVersionId: 60,
      mainMoved: true,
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
    },
    {},
  );
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/change-requests/5': { ...crFixture, access: OWNER },
    '/change-requests/5/merge-preview': preview,
    '/change-requests/5/merge': answer,
  });
  render(
    <MemoryRouter initialEntries={['/cr/5/merge']}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  fireEvent.click(await screen.findByTestId('complete-merge'));
  return api.calls;
}
describe('the merge page when Main has changed', () => {
  it('says why, and compares again with the new Main at once', async () => {
    const calls = await mergeRefused(
      failing(409, MOVED, { code: 'conflict', reason: 'main_moved' }),
    );
    const moved = await screen.findByTestId('main-moved');
    expect(moved.textContent).toContain(MOVED);
    // asked for again without being asked: nobody merges on a comparison of an older Main
    await waitFor(() => expect(previews(calls)).toBe(2));
    expect(within(moved).queryByRole('button')).toBeNull();
  });

  it('says a merge the rules refuse, without offering to compare again (reason merge_blocked)', async () => {
    await mergeRefused(
      failing(409, 'Needs one more approval.', { code: 'conflict', reason: 'merge_blocked' }),
    );
    expect(await screen.findByText('Needs one more approval.')).toBeTruthy();
    expect(screen.queryByTestId('main-moved')).toBeNull();
  });
});

describe('a page that could not load because the server was busy', () => {
  it('offers to try again (503), since waiting is the remedy', () => {
    render(
      <MemoryRouter>
        <ErrorState
          error={new ApiError('The server is busy. Try again in 30 seconds.', 'refused', 503)}
          onRetry={() => undefined}
        />
      </MemoryRouter>,
    );
    expect(screen.getByRole('button', { name: 'Try again' })).toBeTruthy();
  });
});
