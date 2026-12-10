// @vitest-environment jsdom
/** Your own settings: profile, password, the browsers you are signed in on, and API tokens. */
import { cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { Session } from '../../src/shared/api/sessions';
import type { ApiToken } from '../../src/shared/api/tokens';
import { App } from '../../src/web/App';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { ADA, DEMO_INSTANCE, INSTANCE } from './instances';

function openAt(path: string, answers: Record<string, unknown>): FakeCall[] {
  const api = fakeApi({ '/instance': INSTANCE, '/me': ADA, '/bootstrap': bootstrap, ...answers });
  render(
    <MemoryRouter initialEntries={[path]}>
      <App />
    </MemoryRouter>,
  );
  return api.calls;
}
const sent = (calls: FakeCall[], method: string, path: string): unknown =>
  calls.find((c) => c.method === method && c.path === path)?.body;

const THIS: Session = {
  id: 1,
  current: true,
  createdAt: '2026-12-01T09:00:00.000Z',
  lastSeenAt: '2026-12-10T09:00:00.000Z',
  expiresAt: '2026-12-24T09:00:00.000Z',
  device: 'Firefox on macOS',
  address: '127.0.0.1',
};
const OTHER: Session = { ...THIS, id: 2, current: false, device: '' };
const TOKEN: ApiToken = {
  id: 4,
  name: 'Nightly export',
  scope: 'read',
  createdAt: '2026-12-01T09:00:00.000Z',
  expiresAt: null,
  lastUsedAt: null,
};

describe('your settings', () => {
  it('are reached from the person menu', async () => {
    openAt('/', {});
    fireEvent.click(await screen.findByTestId('person-menu'));
    fireEvent.click(screen.getByRole('link', { name: /Your settings/ }));
    expect(await screen.findByRole('heading', { name: 'Your settings' })).toBeTruthy();
  });

  it('save your name, title and team', async () => {
    const calls = openAt('/settings', {
      '/me': (c: FakeCall) => (c.method === 'PATCH' ? { ...ADA, title: 'CFO' } : ADA),
    });
    const title = await screen.findByLabelText(/Title/);
    fireEvent.change(title, { target: { value: ' CFO ' } });
    fireEvent.click(screen.getByRole('button', { name: 'Save profile' }));
    await waitFor(() =>
      expect(sent(calls, 'PATCH', '/me')).toEqual({ name: ADA.name, title: 'CFO', team: ADA.team }),
    );
  });

  it('put a wrong current password on its field', async () => {
    openAt('/settings/password', {
      '/me/password': failing(400, 'Check the highlighted fields.', {
        code: 'invalid_request',
        fields: [{ path: 'currentPassword', message: 'is not your current password' }],
      }),
    });
    fireEvent.change(await screen.findByLabelText('Current password'), {
      target: { value: 'wrong one' },
    });
    fireEvent.change(screen.getByLabelText('New password'), {
      target: { value: 'a long new password' },
    });
    fireEvent.click(screen.getByRole('button', { name: 'Change password' }));
    expect(await screen.findByText('Is not your current password.')).toBeTruthy();
    expect(screen.getByLabelText('Current password').getAttribute('aria-invalid')).toBe('true');
  });

  it('list your sessions and end the others', async () => {
    const calls = openAt('/settings/sessions', {
      '/me/sessions': { items: [THIS, OTHER], nextCursor: null },
      '/me/sessions/end-others': { ended: 1 },
    });
    const list = await screen.findByTestId('sessions');
    expect(await within(list).findByText('This browser')).toBeTruthy();
    expect(within(list).getByText('Unknown browser')).toBeTruthy();
    fireEvent.click(screen.getByRole('button', { name: 'Sign out everywhere else' }));
    await waitFor(() =>
      expect(calls.some((c) => c.method === 'POST' && c.path === '/me/sessions/end-others')).toBe(
        true,
      ),
    );
  });

  it('keep focus in the list once a revoked token or ended session is gone (review of B3)', async () => {
    let revoked = false;
    let ended = false;
    openAt('/settings/tokens', {
      '/me/tokens': () => ({ items: revoked ? [] : [TOKEN], nextCursor: null }),
      '/me/tokens/4': () => {
        revoked = true;
        return { ok: true };
      },
    });
    const revoke = await screen.findByRole('button', { name: 'Revoke Nightly export' });
    revoke.focus();
    fireEvent.click(revoke);
    fireEvent.click(await screen.findByRole('button', { name: 'Revoke' }));
    await waitFor(() => expect(screen.queryByText('Nightly export')).toBeNull());
    await waitFor(() =>
      expect(document.activeElement).toBe(screen.getByRole('heading', { name: 'Your API tokens' })),
    );
    cleanup();
    openAt('/settings/sessions', {
      '/me/sessions': () => ({ items: ended ? [THIS] : [THIS, OTHER], nextCursor: null }),
      '/me/sessions/2': () => {
        ended = true;
        return { ok: true };
      },
    });
    const signOut = await screen.findByRole('button', {
      name: /^Sign out of this unknown browser/,
    });
    signOut.focus();
    fireEvent.click(signOut);
    await waitFor(() =>
      expect(screen.queryByRole('button', { name: /^Sign out of this/ })).toBeNull(),
    );
    await waitFor(() =>
      expect(document.activeElement).toBe(
        screen.getByRole('heading', { name: 'Browsers you are signed in on' }),
      ),
    );
  });

  it('make an API token and show its secret once', async () => {
    const calls = openAt('/settings/tokens', {
      '/me/tokens': (c: FakeCall) =>
        c.method === 'POST'
          ? { token: { ...TOKEN, id: 5, name: 'CI', scope: 'write' }, secret: 'csk_5_secret' }
          : { items: [TOKEN], nextCursor: null },
      '/me/tokens/4': { ok: true },
    });
    expect(await screen.findByText('Nightly export')).toBeTruthy();
    fireEvent.change(screen.getByLabelText('Name'), { target: { value: 'CI' } });
    fireEvent.change(screen.getByLabelText('Access'), { target: { value: 'write' } });
    fireEvent.change(screen.getByLabelText('Expires'), { target: { value: 'never' } });
    fireEvent.click(screen.getByRole('button', { name: 'Make token' }));
    expect(((await screen.findByLabelText('New API token')) as HTMLInputElement).value).toBe(
      'csk_5_secret',
    );
    expect(sent(calls, 'POST', '/me/tokens')).toEqual({
      name: 'CI',
      scope: 'write',
      expiresAt: null,
    });
    fireEvent.click(screen.getByRole('button', { name: 'Revoke Nightly export' }));
    fireEvent.click(await screen.findByRole('button', { name: 'Revoke' }));
    await waitFor(() =>
      expect(calls.some((c) => c.method === 'DELETE' && c.path === '/me/tokens/4')).toBe(true),
    );
  });

  it('are not part of the demo', async () => {
    openAt('/settings', { '/instance': DEMO_INSTANCE, '/me': { ...ADA, id: 'priya' } });
    expect(await screen.findByText(/sample people have no settings/)).toBeTruthy();
  });
});
