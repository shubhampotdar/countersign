// @vitest-environment jsdom
/**
 * Notifications: the count in the top bar, the inbox (reading one opens what it is about), and
 * the choice of which also come by email, said plainly when this server cannot send email.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { Notification } from '../../src/shared/api/notifications';
import { App } from '../../src/web/App';
import { fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { ADA, INSTANCE } from './instances';

const CHECKS: Notification = {
  id: 12,
  type: 'checks',
  createdAt: '2026-12-10T08:00:00.000Z',
  readAt: null,
  actor: null,
  workspace: { id: 1, name: 'Harbor Way' },
  changeRequest: { id: 5, number: 5, title: 'Opex to the 2027 budget' },
  commentId: null,
  text: 'Checks failed on #5 Opex to the 2027 budget.',
};
const EMAIL = {
  review_requested: true,
  review_submitted: true,
  comment: true,
  reply: true,
  mention: true,
  approvals_dismissed: false,
  merged: true,
  closed: false,
  invited: true,
  checks: false,
};

function openAt(path: string, answers: Record<string, unknown>): FakeCall[] {
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': ADA,
    '/bootstrap': bootstrap,
    '/me/notifications/unread-count': { unread: 1 },
    ...answers,
  });
  render(
    <MemoryRouter initialEntries={[path]}>
      <App />
    </MemoryRouter>,
  );
  return api.calls;
}

describe('notifications', () => {
  it('count the unread ones in the top bar', async () => {
    openAt('/', {});
    expect(await screen.findByRole('link', { name: 'Notifications, 1 unread' })).toBeTruthy();
  });

  it('say more than 99 when the server’s count is at its cap, never 100', async () => {
    openAt('/', { '/me/notifications/unread-count': { unread: 100 } });
    const bell = await screen.findByRole('link', { name: 'Notifications, more than 99 unread' });
    expect(bell.textContent).toBe('99+');
  });

  it('are counted again after marking one, or all, read (review of B4)', async () => {
    let unread = 2;
    openAt('/notifications', {
      '/me/notifications/unread-count': () => ({ unread }),
      '/me/notifications': { items: [CHECKS, { ...CHECKS, id: 13 }], nextCursor: null },
      '/me/notifications/12': () => {
        unread = 1;
        return { ...CHECKS, readAt: '2026-12-10T09:00:00.000Z' };
      },
      '/me/notifications/read-all': () => {
        unread = 0;
        return { updated: 1 };
      },
    });
    await screen.findByRole('link', { name: 'Notifications, 2 unread' });
    const [first] = await screen.findAllByTestId('notification');
    fireEvent.click(within(first as HTMLElement).getByRole('button', { name: 'Mark read' }));
    await screen.findByRole('link', { name: 'Notifications, 1 unread' });
    fireEvent.click(screen.getByRole('button', { name: /Mark all read/ }));
    await screen.findByRole('link', { name: 'Notifications' });
  });

  it('are listed in the inbox, and reading one marks it read', async () => {
    const calls = openAt('/notifications', {
      '/me/notifications': { items: [CHECKS], nextCursor: null },
      '/me/notifications/12': { ...CHECKS, readAt: '2026-12-10T09:00:00.000Z' },
      '/change-requests/5': () => new Response('{}', { status: 404 }),
    });
    const row = await screen.findByTestId('notification');
    expect(row.textContent).toContain('Checks failed on #5');
    expect(row.textContent).toContain('Harbor Way');
    fireEvent.click(within(row).getByRole('link'));
    await waitFor(() =>
      expect(calls.find((c) => c.path === '/me/notifications/12')?.body).toEqual({ read: true }),
    );
  });

  it('offer each kind by email, saying when this server cannot send it', async () => {
    const calls = openAt('/settings/notifications', {
      '/me/notification-preferences': (call: FakeCall) =>
        call.method === 'PATCH'
          ? { email: { ...EMAIL, checks: true }, emailAvailable: false }
          : { email: EMAIL, emailAvailable: false },
    });
    expect((await screen.findByText(/Choose what also comes by email/)).textContent).toContain(
      'At most 20 emails an hour reach you; the rest wait here in the app.',
    );
    expect((await screen.findByTestId('email-unavailable')).textContent).toMatch(
      /cannot send email/,
    );
    fireEvent.click(screen.getByLabelText('Checks fail or do not run'));
    await waitFor(() =>
      expect(calls.find((c) => c.method === 'PATCH')?.body).toEqual({ email: { checks: true } }),
    );
  });
});
