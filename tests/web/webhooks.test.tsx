// @vitest-environment jsdom
/**
 * Webhooks, for a workspace's owners: add one (its secret shown once, with how deliveries are
 * signed), see its deliveries, send one again. Nobody else is offered them.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { KnownPeople } from '../../src/web/people';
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
  refusals: {},
};
const EDITOR: WorkspaceAccess = {
  role: 'editor',
  actions: ['read', 'comment', 'contribute'],
  refusals: {
    administer:
      'You are an editor in this workspace; only owners can change the settings and members of this workspace.',
  },
};
const HOOK: Webhook = {
  id: 7,
  workspaceId: 1,
  url: 'https://ci.example.com/countersign',
  description: 'Build the closing binder',
  events: ['change_request.merged'],
  active: true,
  disabledAt: null,
  disabledReason: null,
  droppedCount: 0,
  droppedSince: null,
  revision: 1,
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
/** the server's words for a webhook that is off */
const OFF_WORDS = 'This webhook is turned off, so nothing is sent to it. Turn it on first.';
const SECRET = 'whsec_0123456789abcdefghijklmnopqrstuvwxyzABCDEFG';

function open(access: WorkspaceAccess, answers: Record<string, unknown>): FakeCall[] {
  const api = fakeApi({
    '/bootstrap': bootstrap,
    '/workspaces/1/members': { items: [], nextCursor: null },
    '/workspaces/1/invitations': { items: [], nextCursor: null, users: {} },
    ...answers,
  });
  render(
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <KnownPeople users={bootstrap.users}>
            <SettingsTab
              workspace={WORKSPACE_1.workspace}
              access={access}
              onSaved={() => undefined}
            />
          </KnownPeople>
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
        call.method === 'POST' ? { webhook: HOOK, secret: SECRET } : { items: [], users: {} },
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
      '/workspaces/1/webhooks': { items: [HOOK], users: {} },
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

  it('replace a secret only once asked, name the webhook, and drop it when the webhook goes (review of B4)', async () => {
    let removed = false;
    const calls = open(OWNER, {
      '/workspaces/1/webhooks': () => ({ items: removed ? [] : [HOOK], users: {} }),
      '/webhooks/7/secret': { webhook: HOOK, secret: SECRET },
      '/webhooks/7': () => {
        removed = true;
        return { ok: true };
      },
    });
    const row = await screen.findByTestId('webhook');
    fireEvent.click(within(row).getByRole('button', { name: 'Replace secret' }));
    const asking = await screen.findByRole('dialog');
    expect(asking.textContent).toContain(HOOK.url);
    expect(asking.textContent).toMatch(/old secret stops working/);
    expect(calls.some((c) => c.path === '/webhooks/7/secret')).toBe(false);
    fireEvent.click(within(asking).getByRole('button', { name: 'Replace secret' }));
    const said = await screen.findByRole('status', { name: /signing secret/i });
    // the place it is said is there before the new secret comes into it
    const secret = await within(said).findByLabelText('Webhook signing secret');
    expect(said.textContent).toContain(HOOK.url);
    expect((secret as HTMLInputElement).value).toBe(SECRET);
    fireEvent.click(within(row).getByRole('button', { name: 'Remove' }));
    fireEvent.click(
      within(await screen.findByRole('dialog')).getByRole('button', { name: 'Remove' }),
    );
    await waitFor(() => expect(screen.queryByTestId('webhook')).toBeNull());
    expect(screen.queryByLabelText('Webhook signing secret')).toBeNull();
    await waitFor(() => expect(document.activeElement?.textContent).toBe('Webhooks'));
  });

  it('load the deliveries again after a test is sent, and once more a moment later', async () => {
    let asked = 0;
    const calls = open(OWNER, {
      '/workspaces/1/webhooks': { items: [HOOK], users: {} },
      '/webhooks/7/deliveries': () => {
        asked += 1;
        return {
          items:
            asked > 1
              ? [{ ...FAILED, id: 40, event: 'ping', status: 'delivered', error: null }]
              : [],
          nextCursor: null,
        };
      },
      '/webhooks/7/ping': { ...FAILED, id: 40, event: 'ping', status: 'pending', error: null },
    });
    const row = await screen.findByTestId('webhook');
    fireEvent.click(within(row).getByRole('button', { name: /Deliveries/ }));
    await within(row).findByText('Nothing sent yet.');
    fireEvent.click(within(row).getByRole('button', { name: 'Send a test' }));
    await within(row).findByTestId('delivery');
    const before = asked;
    await waitFor(() => expect(asked).toBeGreaterThan(before));
    expect(within(row).getByRole('button', { name: 'Refresh deliveries' })).toBeTruthy();
    expect(calls.some((c) => c.path === '/webhooks/7/ping')).toBe(true);
  });

  it('tie the "choose an event" error to the events chosen', async () => {
    open(OWNER, { '/workspaces/1/webhooks': { items: [], users: {} } });
    const card = await screen.findByTestId('webhooks');
    fireEvent.change(within(card).getByLabelText('Address to send to'), {
      target: { value: HOOK.url },
    });
    fireEvent.click(within(card).getByRole('button', { name: 'Add webhook' }));
    const events = within(card).getByRole('group', { name: 'Send when' });
    await waitFor(() => expect(events.getAttribute('aria-describedby')).toBeTruthy());
    const error = document.getElementById(events.getAttribute('aria-describedby') ?? '');
    expect(error?.textContent).toMatch(/event/);
  });

  it('say when the server turned one off after failing, and why, and turn it on again', async () => {
    const OFF: Webhook = {
      ...HOOK,
      active: false,
      disabledAt: '2026-12-09T10:00:00.000Z',
      disabledReason: 'Turned off after 20 failed deliveries in a row since 8 Dec.',
    };
    const calls = open(OWNER, {
      '/workspaces/1/webhooks': { items: [OFF], users: {} },
      '/webhooks/7': { ...HOOK, disabledAt: null, disabledReason: null },
    });
    const row = await screen.findByTestId('webhook');
    expect(row.textContent).toContain('Turned off by the server');
    expect(within(row).getByTestId('webhook-turned-off').childElementCount).toBe(1);
    expect(row.textContent).toContain(OFF.disabledReason);
    expect(row.textContent).not.toContain('paused');
    // the test is sent once it is on: the advice never points at a button that is off
    expect(row.textContent).toContain('turn it on again, then use “Send a test”');
    fireEvent.click(within(row).getByRole('button', { name: 'Turn on again' }));
    await waitFor(() =>
      expect(calls.find((c) => c.method === 'PATCH')?.body).toEqual({ active: true, revision: 1 }),
    );
  });

  it('show the server’s words, with when to try again, when too many tests were sent', async () => {
    const WORDS = 'Too many test deliveries and redeliveries. Try again in 12 minutes.';
    open(OWNER, {
      '/workspaces/1/webhooks': { items: [HOOK], users: {} },
      '/webhooks/7/ping': () =>
        Response.json(
          { error: WORDS, code: 'rate_limited', requestId: 'req-1' },
          { status: 429, headers: { 'retry-after': '720' } },
        ),
    });
    const row = await screen.findByTestId('webhook');
    fireEvent.click(within(row).getByRole('button', { name: 'Send a test' }));
    expect(await screen.findByText(WORDS)).toBeTruthy();
  });

  it('say how many events were not sent, since when, and why', async () => {
    open(OWNER, {
      '/workspaces/1/webhooks': {
        items: [{ ...HOOK, droppedCount: 3, droppedSince: '2026-12-09T07:00:00.000Z' }],
        users: {},
      },
    });
    const dropped = await screen.findByTestId('webhook-dropped');
    expect(dropped.textContent).toContain('3 events were not sent, the first');
    // a banner lays out its children apart: the sentence is one of them, so it reads as one
    expect(dropped.childElementCount).toBe(1);
    expect(dropped.textContent).toContain('100 deliveries were already waiting');
    expect(dropped.querySelector('time')?.getAttribute('datetime')).toBe(
      '2026-12-09T07:00:00.000Z',
    );
  });

  it('say nothing of dropped events when none were', async () => {
    open(OWNER, { '/workspaces/1/webhooks': { items: [HOOK], users: {} } });
    await screen.findByTestId('webhook');
    expect(screen.queryByTestId('webhook-dropped')).toBeNull();
  });

  it('offer no test or redelivery for a webhook that is off, and say why', async () => {
    open(OWNER, {
      '/workspaces/1/webhooks': { items: [{ ...HOOK, active: false }], users: {} },
      '/webhooks/7/deliveries': { items: [FAILED], nextCursor: null },
    });
    const row = await screen.findByTestId('webhook');
    const test = within(row).getByRole('button', { name: 'Send a test', description: OFF_WORDS });
    expect((test as HTMLButtonElement).disabled).toBe(true);
    fireEvent.click(within(row).getByRole('button', { name: /Deliveries/ }));
    const delivery = await within(row).findByTestId('delivery');
    const again = within(delivery).getByRole('button', {
      name: 'Send again',
      description: OFF_WORDS,
    });
    expect((again as HTMLButtonElement).disabled).toBe(true);
  });

  it('show the server’s words and the webhook as it is now, when it was turned off meanwhile', async () => {
    let off = false;
    open(OWNER, {
      '/workspaces/1/webhooks': () => ({ items: [{ ...HOOK, active: !off }], users: {} }),
      '/webhooks/7/ping': () => {
        off = true;
        return Response.json(
          { error: OFF_WORDS, code: 'conflict', reason: 'webhook_inactive', requestId: 'req-2' },
          { status: 409 },
        );
      },
    });
    const row = await screen.findByTestId('webhook');
    fireEvent.click(within(row).getByRole('button', { name: 'Send a test' }));
    expect(await screen.findByText(OFF_WORDS, { selector: '.toasts *' })).toBeTruthy();
    await waitFor(() =>
      expect(
        (
          within(screen.getByTestId('webhook')).getByRole('button', {
            name: 'Send a test',
          }) as HTMLButtonElement
        ).disabled,
      ).toBe(true),
    );
  });
});
