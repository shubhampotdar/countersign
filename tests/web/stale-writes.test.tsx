// @vitest-environment jsdom
/**
 * Two writes that act on what was shown. Discarding a draft that someone closed or merged meanwhile
 * is refused (`draft_not_active`): the page says so and shows the draft as it is, with no dialog
 * left offering to discard it again. Replacing a webhook's secret names the revision shown, and
 * since the replacement moves the revision on, the webhook is loaded again afterwards.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { WorkspaceAccess } from '../../src/shared/api/members';
import type { Webhook } from '../../src/shared/api/webhooks';
import { App } from '../../src/web/App';
import { SettingsTab } from '../../src/web/pages/workspace/settings/SettingsTab';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import draft5 from './fixtures/drafts-5.json';
import { WORKSPACE_1 } from './fixtures/typed';
import { INSTANCE, PRIYA } from './instances';

const OWNER: WorkspaceAccess = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const CLOSED_WORDS = 'This draft has already been merged or closed.';

describe('discarding a draft closed meanwhile', () => {
  it('says so, closes the dialog and shows the draft as it is now', async () => {
    let closed = false;
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      '/me/notifications/unread-count': { unread: 0 },
      '/drafts/5': () => ({
        ...draft5,
        cr: null,
        access: OWNER,
        draft: { ...draft5.draft, status: closed ? 'closed' : 'active' },
      }),
      '/drafts/5/close': () => {
        closed = true;
        return failing(409, CLOSED_WORDS, { code: 'conflict', reason: 'draft_not_active' })();
      },
    });
    render(
      <MemoryRouter initialEntries={['/d/5']}>
        <ToastProvider>
          <App />
        </ToastProvider>
      </MemoryRouter>,
    );
    fireEvent.click(await screen.findByRole('button', { name: /Discard draft/ }));
    fireEvent.click(await screen.findByTestId('confirm-discard'));
    expect(await screen.findByText(CLOSED_WORDS)).toBeTruthy();
    expect(await screen.findByTestId('draft-not-active')).toBeTruthy();
    expect(screen.queryByTestId('confirm-discard')).toBeNull();
    expect(api.calls.filter((c) => c.path === '/drafts/5').length).toBeGreaterThan(1);
  });
});

describe('replacing a webhook’s secret', () => {
  it('names the revision shown, and loads the webhook again after', async () => {
    const hook: Webhook = {
      id: 7,
      workspaceId: 1,
      url: 'https://ci.example.com/countersign',
      description: '',
      events: ['change_request.merged'],
      active: true,
      revision: 3,
      disabledAt: null,
      disabledReason: null,
      droppedCount: 0,
      droppedSince: null,
      createdBy: 'priya',
      createdAt: '2026-12-01T09:00:00.000Z',
      lastDelivery: null,
    };
    const api = fakeApi({
      '/bootstrap': bootstrap,
      '/workspaces/1/members': { items: [], nextCursor: null },
      '/workspaces/1/invitations': { items: [], nextCursor: null, users: {} },
      '/workspaces/1/webhooks': { items: [hook], users: {} },
      '/webhooks/7/secret': {
        webhook: { ...hook, revision: 4 },
        secret: 'whsec_0123456789abcdefghijklmnopqrstuvwxyzABCDEFG',
      },
    });
    render(
      <MemoryRouter>
        <ToastProvider>
          <SessionProvider userId="priya" account={null}>
            <KnownPeople users={bootstrap.users}>
              <SettingsTab
                workspace={WORKSPACE_1.workspace}
                access={OWNER}
                onSaved={() => undefined}
              />
            </KnownPeople>
          </SessionProvider>
        </ToastProvider>
      </MemoryRouter>,
    );
    const row = await screen.findByTestId('webhook');
    fireEvent.click(within(row).getByRole('button', { name: 'Replace secret' }));
    const asking = await screen.findByRole('dialog');
    const listed = (): number =>
      api.calls.filter((c) => c.path === '/workspaces/1/webhooks').length;
    const before = listed();
    fireEvent.click(within(asking).getByRole('button', { name: 'Replace secret' }));
    await waitFor(() =>
      expect(api.calls.find((c) => c.path === '/webhooks/7/secret')?.body).toEqual({ revision: 3 }),
    );
    await waitFor(() => expect(listed()).toBeGreaterThan(before));
  });
});
