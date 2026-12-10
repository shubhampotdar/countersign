// @vitest-environment jsdom
/**
 * Webhooks, for a workspace's owners: add one (its secret shown once, with how deliveries are
 * signed), see its deliveries, send one again. Nobody else is offered them.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { WorkspaceAccess } from '../../src/shared/api/members';
import type { Webhook, WebhookDelivery } from '../../src/shared/api/webhooks';
import { SettingsTab } from '../../src/web/pages/workspace/settings/SettingsTab';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { WORKSPACE_1 } from './fixtures/typed';

const OWNER: WorkspaceAccess = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
};
const EDITOR: WorkspaceAccess = { role: 'editor', actions: ['read', 'comment', 'contribute'] };
const HOOK: Webhook = {
  id: 7,
  workspaceId: 1,
  url: 'https://ci.example.com/countersign',
  description: 'Build the closing binder',
  events: ['change_request.merged'],
  active: true,
  createdBy: 'priya',
  createdAt: '2026-12-01T09:00:00.000Z',
  lastDelivery: { status: 'failed', at: '2026-12-09T09:00:00.000Z' },
};
const FAILED: WebhookDelivery = {
  id: 31,
  webhookId: 7,
  event: 'change_request.merged',
  status: 'failed',
  attempts: 6,
  responseStatus: 502,
  error: 'The receiver answered 502',
  durationMs: 840,
  createdAt: '2026-12-09T08:00:00.000Z',
  lastAttemptAt: '2026-12-09T09:00:00.000Z',
  nextAttemptAt: null,
  redeliveryOf: null,
};
const SECRET = 'whsec_0123456789abcdefghijklmnopqrstuvwxyzABCDEFG';

function open(access: WorkspaceAccess, answers: Record<string, unknown>): FakeCall[] {
  const api = fakeApi({
    '/bootstrap': bootstrap,
    '/workspaces/1/members': { items: [], nextCursor: null },
    '/workspaces/1/invitations': { items: [], nextCursor: null },
    ...answers,
  });
  render(
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <SettingsTab
            workspace={WORKSPACE_1.workspace}
            access={access}
            onSaved={() => undefined}
          />
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>,
  );
  return api.calls;
}

describe('webhooks', () => {
  it('are not offered to someone who does not own the workspace', async () => {
    open(EDITOR, {});
    await screen.findByTestId('members');
    expect(screen.queryByTestId('webhooks')).toBeNull();
  });

  it('are added with the events chosen, the secret shown once with how deliveries are signed', async () => {
    const calls = open(OWNER, {
      '/workspaces/1/webhooks': (call: FakeCall) =>
        call.method === 'POST' ? { webhook: HOOK, secret: SECRET } : { items: [] },
    });
    const card = await screen.findByTestId('webhooks');
    fireEvent.change(within(card).getByLabelText('Address to send to'), {
      target: { value: HOOK.url },
    });
    fireEvent.click(within(card).getByLabelText(/merged/));
    fireEvent.click(within(card).getByRole('button', { name: 'Add webhook' }));
    const secret = await within(card).findByLabelText('Webhook signing secret');
    expect((secret as HTMLInputElement).value).toBe(SECRET);
    expect(card.textContent).toContain('X-Countersign-Signature');
    const sent = calls.find((c) => c.method === 'POST' && c.path === '/workspaces/1/webhooks');
    expect(sent?.body).toMatchObject({ url: HOOK.url, events: ['change_request.merged'] });
  });

  it('show their deliveries, and send a failed one again', async () => {
    const calls = open(OWNER, {
      '/workspaces/1/webhooks': { items: [HOOK] },
      '/webhooks/7/deliveries': { items: [FAILED], nextCursor: null },
      '/webhook-deliveries/31/redeliver': {
        ...FAILED,
        id: 32,
        status: 'pending',
        redeliveryOf: 31,
      },
    });
    const row = await screen.findByTestId('webhook');
    expect(row.textContent).toContain(HOOK.url);
    fireEvent.click(within(row).getByRole('button', { name: /Deliveries/ }));
    const delivery = await within(row).findByTestId('delivery');
    expect(delivery.textContent).toContain('The receiver answered 502');
    fireEvent.click(within(delivery).getByRole('button', { name: 'Send again' }));
    await waitFor(() =>
      expect(calls.some((c) => c.path === '/webhook-deliveries/31/redeliver')).toBe(true),
    );
  });
});
