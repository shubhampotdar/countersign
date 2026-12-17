// @vitest-environment jsdom
/**
 * What the platform and engine send that the app must say plainly: checks that did not run are
 * not counted as passing, notices about a coarser diff or merge come before the result they
 * qualify, and the links the server builds open the pages that read them.
 */
import { render, screen, waitFor } from '@testing-library/react';
import { KnownPeople } from '../../src/web/people';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { DocModel, WorkbookModel } from '../../src/engine/browser';
import type { DocDiff, WorkbookDiff } from '../../src/shared/api/engine';
import type { MergePreview } from '../../src/shared/api/change-requests';
import { invitationLink, passwordResetLink } from '../../src/shared/api/links';
import type { ActivityEvent } from '../../src/shared/api/records';
import type { ChangeRequestSummary } from '../../src/shared/api/workspaces';
import { App } from '../../src/web/App';
import { DocDiffView } from '../../src/web/components/doc-diff/DocDiffView';
import { describe as describeEvent } from '../../src/web/components/timeline/describe';
import { XlsxDiffView } from '../../src/web/components/xlsx-diff/XlsxDiffView';
import { RequestsTab } from '../../src/web/pages/workspace/RequestsTab';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi } from './fake-api';
import { INSTANCE, PRIYA } from './instances';
import { forDecisions } from './merge-preview-answer';
import bootstrap from './fixtures/bootstrap.json';
import crPage from './fixtures/change-requests-5.json';
import { WORKSPACE_1 as workspace } from './fixtures/typed';
import { NO_DOC_COUNTS } from './fixtures/counts';

function openRequestWith(checks: ChangeRequestSummary['checks']): ChangeRequestSummary {
  const open = workspace.requests.find((r) => r.status === 'open');
  if (!open) throw new Error('the fixture has an open request');
  return { ...open, checks };
}

describe('checks that did not run', () => {
  it('are not shown as passing in the list of requests', () => {
    fakeApi({ '/bootstrap': bootstrap });
    render(
      <MemoryRouter>
        <SessionProvider userId="priya" account={null}>
          <KnownPeople users={bootstrap.users}>
            <RequestsTab
              requests={[openRequestWith({ total: 3, failed: 0, notRun: 1 })]}
              totals={{ openRequests: 1, mergedRequests: 0, closedRequests: 0 }}
            />
          </KnownPeople>
        </SessionProvider>
      </MemoryRouter>,
    );
    expect(screen.queryByText('Checks passing')).toBeNull();
    expect(screen.getByText('1 check did not run')).toBeTruthy();
  });

  it('are counted in the timeline instead of "all passed"', () => {
    const event: ActivityEvent = {
      id: 1,
      workspaceId: 1,
      fileId: 1,
      crId: 5,
      type: 'cr.checks',
      actorId: null,
      data: { total: 3, failed: 0, notRun: 2, passed: 1 },
      createdAt: '2026-12-10T09:30:00.000Z',
    };
    render(<p>{describeEvent(event)}</p>);
    const text = document.body.textContent ?? '';
    expect(text).not.toContain('all 3 passed');
    expect(text).toContain('2 did not run');
  });
});

const closed = (actorId: string | null, note?: string): ActivityEvent => ({
  id: 2,
  workspaceId: 1,
  fileId: 1,
  crId: 5,
  type: 'cr.closed',
  actorId,
  data: note ? { note } : {},
  createdAt: '2026-12-10T09:30:00.000Z',
});

describe('a change request closed by an upgrade', () => {
  const NOTE =
    'Closed by an upgrade: #7 is open on the same draft, and a draft may have only one open change request.';
  it('says why in the timeline, with nobody named as having closed it', () => {
    render(
      <KnownPeople users={bootstrap.users}>
        <p>{describeEvent(closed(null, NOTE))}</p>
      </KnownPeople>,
    );
    expect(document.body.textContent).toBe(NOTE);
  });

  it('still names the person who closed one by hand', () => {
    render(
      <SessionProvider userId="marcus" account={null}>
        <KnownPeople users={bootstrap.users}>
          <p>{describeEvent(closed('priya'))}</p>
        </KnownPeople>
      </SessionProvider>,
    );
    expect(document.body.textContent).toContain('closed this without merging');
  });
});

const NOTICE = 'Rows were lined up by position, because the sheet is too large to match them.';

describe('notices from the engine', () => {
  it('come first in a document diff', () => {
    const diff: DocDiff = {
      blocks: [],
      counts: NO_DOC_COUNTS,
      summary: '',
      notices: [NOTICE],
    };
    const empty: DocModel = { blocks: [] };
    render(<DocDiffView diff={diff} before={empty} after={empty} />);
    expect(screen.getByTestId('notices').textContent).toContain(NOTICE);
  });

  it('come first in a workbook diff, even one with nothing else to show', () => {
    const diff = { sheets: [], summary: '', notices: [NOTICE] } as unknown as WorkbookDiff;
    const empty: WorkbookModel = { sheets: [] };
    render(<XlsxDiffView diff={diff} before={empty} after={empty} />);
    expect(screen.getByTestId('notices').textContent).toContain(NOTICE);
  });

  it('come first on the merge page, before what the merge combined', async () => {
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
        notices: [NOTICE],
      },
      {},
    );
    fakeApi({
      '/instance': INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      '/change-requests/5': crPage,
      '/change-requests/5/merge-preview': preview,
    });
    render(
      <MemoryRouter initialEntries={['/cr/5/merge']}>
        <ToastProvider>
          <App />
        </ToastProvider>
      </MemoryRouter>,
    );
    const notices = await screen.findByTestId('notices');
    expect(notices.textContent).toContain(NOTICE);
    const combined = screen.getByText(/No conflicts/);
    expect(
      notices.compareDocumentPosition(combined) & Node.DOCUMENT_POSITION_FOLLOWING,
    ).toBeTruthy();
  });
});

/** The path and fragment of a link the server built, as the browser opens it. */
function opened(link: string): string {
  const url = new URL(link);
  return url.pathname + url.hash;
}

describe('links the server builds', () => {
  const TOKEN = 'tok+/=1';

  it('open the invitation page with the token, signed out', async () => {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': failing(401, 'Sign in to continue.'),
      '/invitations/lookup': failing(404, 'Not found.'),
    });
    render(
      <MemoryRouter initialEntries={[opened(invitationLink('http://127.0.0.1:4333/', TOKEN))]}>
        <App />
      </MemoryRouter>,
    );
    await waitFor(() =>
      expect(api.calls.find((c) => c.path === '/invitations/lookup')?.body).toEqual({
        token: TOKEN,
      }),
    );
  });

  it('open the invitation page with the token, signed in', async () => {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      '/invitations/lookup': failing(404, 'Not found.'),
    });
    render(
      <MemoryRouter initialEntries={[opened(invitationLink('https://countersign.example', TOKEN))]}>
        <App />
      </MemoryRouter>,
    );
    await waitFor(() =>
      expect(api.calls.find((c) => c.path === '/invitations/lookup')?.body).toEqual({
        token: TOKEN,
      }),
    );
  });

  it('open the password reset page with the token', async () => {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': failing(401, 'Sign in to continue.'),
      '/auth/password-reset/lookup': failing(404, 'Not found.'),
    });
    render(
      <MemoryRouter initialEntries={[opened(passwordResetLink('http://127.0.0.1:4333', TOKEN))]}>
        <App />
      </MemoryRouter>,
    );
    await waitFor(() =>
      expect(api.calls.find((c) => c.path === '/auth/password-reset/lookup')?.body).toEqual({
        token: TOKEN,
      }),
    );
  });
});
