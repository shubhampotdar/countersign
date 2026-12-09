// @vitest-environment jsdom
/**
 * Who is using the app: a fresh install's setup, signing in and being sent back to the page that
 * asked, a session that ends mid-work, invitation and reset links, and the demo's person menu.
 */
import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { Me } from '../../src/shared/api/identity';
import type { InstanceInfo } from '../../src/shared/api/instance';
import { App } from '../../src/web/App';
import { request } from '../../src/web/api/client';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import workspace from './fixtures/workspaces-1.json';

const INSTANCE: InstanceInfo = {
  name: 'Countersign',
  version: '1.0.0',
  commit: null,
  demo: false,
  setupRequired: false,
  emailEnabled: true,
  maxUploadBytes: 50_000_000,
};

const ADA: Me = {
  id: 'ada',
  name: 'Ada Lovelace',
  email: 'ada@example.com',
  title: 'Controller',
  team: 'Finance',
  initials: 'AL',
  color: '#2b55a3',
  role: 'admin',
  createdAt: '2026-12-10T09:30:00.000Z',
};

function openAt(path: string): void {
  render(
    <MemoryRouter initialEntries={[path]}>
      <App />
    </MemoryRouter>,
  );
}

const field = (name: string): HTMLElement => screen.getByLabelText(name);
const type = (name: string, value: string): void => {
  fireEvent.change(field(name), { target: { value } });
};
const posted = (calls: FakeCall[], path: string): FakeCall[] =>
  calls.filter((c) => c.method === 'POST' && c.path === path);

describe('a fresh install', () => {
  it('shows only the setup page, checks the form with the contract, then signs in', async () => {
    const api = fakeApi({
      '/instance': { ...INSTANCE, setupRequired: true },
      '/auth/setup': ADA,
      '/bootstrap': bootstrap,
    });
    openAt('/w/1');
    await screen.findByRole('heading', { name: 'Welcome to Countersign' });

    type('Email', 'not an address');
    type('Password', 'short');
    fireEvent.click(screen.getByRole('button', { name: 'Create account' }));
    expect(await screen.findByText('Must not be empty.')).toBeTruthy();
    expect(screen.getByText('Must be an email address.')).toBeTruthy();
    expect(screen.getByText('Must be at least 10 characters.')).toBeTruthy();
    expect(field('Your name').getAttribute('aria-invalid')).toBe('true');
    expect(posted(api.calls, '/auth/setup')).toHaveLength(0);

    type('Your name', 'Ada Lovelace');
    type('Email', ' Ada@Example.com ');
    type('Password', 'correct horse battery');
    fireEvent.click(screen.getByRole('button', { name: 'Create account' }));
    await screen.findByRole('button', { name: /Ada Lovelace/ });
    // what the schema made of the form is what was sent: the address trimmed and lower-cased
    expect(posted(api.calls, '/auth/setup')[0].body).toEqual({
      name: 'Ada Lovelace',
      email: 'ada@example.com',
      password: 'correct horse battery',
    });
  });
});

describe('signing in', () => {
  it('asks for sign-in first, says why it was refused, then goes to the page that asked', async () => {
    let attempts = 0;
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': failing(401, 'Sign in to continue.'),
      '/auth/sign-in': () => {
        attempts += 1;
        return attempts === 1 ? failing(401, 'That email and password do not match.')() : ADA;
      },
      '/bootstrap': bootstrap,
    });
    openAt('/w/2');
    await screen.findByRole('heading', { name: 'Sign in' });
    type('Email', 'ada@example.com');
    type('Password', 'wrong password');
    fireEvent.click(screen.getByRole('button', { name: 'Sign in' }));
    const alert = await screen.findByRole('alert');
    expect(alert.textContent).toContain('That email and password do not match.');
    expect(within(alert).getByTestId('request-id').textContent).toBe('Reference req-test-1');

    type('Password', 'the right password');
    fireEvent.click(screen.getByRole('button', { name: 'Sign in' }));
    await waitFor(() => expect(api.calls.some((c) => c.path === '/workspaces/2')).toBe(true));
  });

  it('never sends a person off the site after signing in', async () => {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': failing(401, 'Sign in to continue.'),
      '/auth/sign-in': ADA,
      '/bootstrap': bootstrap,
    });
    openAt('/sign-in?next=//evil.example/w/1');
    await screen.findByRole('heading', { name: 'Sign in' });
    type('Email', 'ada@example.com');
    type('Password', 'the right password');
    fireEvent.click(screen.getByRole('button', { name: 'Sign in' }));
    await screen.findByRole('heading', { name: 'Workspaces' });
    expect(api.calls.some((c) => c.path.includes('evil'))).toBe(false);
  });

  it('signs out from the person menu', async () => {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': ADA,
      '/auth/sign-out': { ok: true },
      '/bootstrap': bootstrap,
    });
    openAt('/');
    fireEvent.click(await screen.findByRole('button', { name: /Ada Lovelace/ }));
    fireEvent.click(screen.getByRole('button', { name: 'Sign out' }));
    await screen.findByRole('heading', { name: 'Sign in' });
    expect(posted(api.calls, '/auth/sign-out')).toHaveLength(1);
  });
});

describe('a session that ends mid-work', () => {
  it('keeps the page and asks to sign in again over it', async () => {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': ADA,
      '/bootstrap': bootstrap,
      '/drafts/1/close': failing(401, 'Your session has ended.'),
      '/auth/sign-in': ADA,
    });
    openAt('/');
    await screen.findByRole('heading', { name: 'Workspaces' });
    await act(async () => {
      await request('/drafts/1/close', { body: {} }).catch(() => undefined);
    });
    const dialog = await screen.findByRole('dialog', { name: 'Your session has ended' });
    // the page is still there behind it
    expect(screen.getByRole('heading', { name: 'Workspaces' })).toBeTruthy();
    expect(document.activeElement).toBe(within(dialog).getByLabelText('Password'));
    expect((within(dialog).getByLabelText('Email') as HTMLInputElement).value).toBe(
      'ada@example.com',
    );
    fireEvent.change(within(dialog).getByLabelText('Password'), {
      target: { value: 'the right password' },
    });
    fireEvent.click(within(dialog).getByRole('button', { name: 'Sign in' }));
    await waitFor(() => expect(screen.queryByRole('dialog')).toBeNull());
    expect(posted(api.calls, '/auth/sign-in')).toHaveLength(1);
  });
});

describe('signing in again', () => {
  it('loads again what failed because the session had ended (review of B1)', async () => {
    let workspaceLoads = 0;
    fakeApi({
      '/instance': INSTANCE,
      '/me': ADA,
      '/bootstrap': bootstrap,
      '/workspaces/1': () => {
        workspaceLoads += 1;
        return workspaceLoads === 1 ? failing(401, 'Your session has ended.')() : workspace;
      },
      '/auth/sign-in': ADA,
    });
    openAt('/w/1');
    const dialog = await screen.findByRole('dialog', { name: 'Your session has ended' });
    fireEvent.change(within(dialog).getByLabelText('Password'), {
      target: { value: 'the right password' },
    });
    fireEvent.click(within(dialog).getByRole('button', { name: 'Sign in' }));
    // no "Try again" needed: the page fills in once the person is back
    expect(await screen.findByRole('heading', { name: workspace.workspace.name })).toBeTruthy();
    expect(workspaceLoads).toBe(2);
  });
});

describe('links with a token', () => {
  it('makes an account from an invitation and lands in its workspace', async () => {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': failing(401, 'Sign in to continue.'),
      '/invitations/lookup': {
        workspace: { id: 2, name: 'Bayview Medical Portfolio' },
        email: 'grace@example.com',
        role: 'reviewer',
        invitedBy: { name: 'Ada Lovelace' },
        expiresAt: '2026-12-17T09:30:00.000Z',
        accountExists: false,
      },
      '/invitations/accept': {
        me: { ...ADA, id: 'grace', email: 'grace@example.com' },
        workspaceId: 2,
      },
      '/bootstrap': bootstrap,
    });
    openAt('/invite#tok-123');
    const offer = await screen.findByTestId('invitation-offer');
    expect(offer.textContent).toContain('Ada Lovelace invited grace@example.com');
    expect(offer.textContent).toContain('as a reviewer');
    expect(posted(api.calls, '/invitations/lookup')[0].body).toEqual({ token: 'tok-123' });

    type('Your name', 'Grace Hopper');
    type('Choose a password', 'a long enough password');
    fireEvent.click(screen.getByRole('button', { name: 'Create account and join' }));
    await waitFor(() => expect(api.calls.some((c) => c.path === '/workspaces/2')).toBe(true));
    expect(posted(api.calls, '/invitations/accept')[0].body).toEqual({
      token: 'tok-123',
      name: 'Grace Hopper',
      password: 'a long enough password',
    });
  });

  it('says plainly when a reset link no longer works', async () => {
    fakeApi({
      '/instance': INSTANCE,
      '/me': failing(401, 'Sign in to continue.'),
      '/auth/password-reset/lookup': failing(404, 'Not found.'),
    });
    openAt('/reset-password#used-token');
    await screen.findByRole('heading', { name: 'This link no longer works' });
    expect(screen.getByRole('link', { name: 'Reset your password' })).toBeTruthy();
  });

  it('sends a reset link without saying whether the address has an account', async () => {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': failing(401, 'Sign in to continue.'),
      '/auth/password-reset': { ok: true },
    });
    openAt('/forgot-password');
    await screen.findByRole('heading', { name: 'Reset your password' });
    type('Email', 'someone@example.com');
    fireEvent.click(screen.getByRole('button', { name: 'Send link' }));
    await screen.findByRole('heading', { name: 'Check your email' });
    expect(screen.getByText(/If someone@example.com has an account/)).toBeTruthy();
    expect(posted(api.calls, '/auth/password-reset')).toHaveLength(1);
  });
});

describe('the demo', () => {
  it('needs no sign-in, says it is a demo, and signs in as the sample person picked', async () => {
    const priya = { ...ADA, id: 'priya', name: 'Priya', email: null };
    const api = fakeApi({
      '/instance': { ...INSTANCE, demo: true },
      '/me': priya,
      '/demo/sign-in': (call: FakeCall) => ({
        ...priya,
        id: (call.body as { userId: string }).userId,
      }),
      '/bootstrap': bootstrap,
    });
    openAt('/');
    await screen.findByTestId('demo-note');
    fireEvent.click(await screen.findByTestId('user-switcher'));
    fireEvent.click(screen.getByTestId('as-marcus'));
    await waitFor(() =>
      expect(posted(api.calls, '/demo/sign-in').map((c) => c.body)).toEqual([{ userId: 'marcus' }]),
    );
  });

  it('acts through the x-user-id header on a server from before sign-in', async () => {
    const api = fakeApi({ '/bootstrap': bootstrap });
    localStorage.removeItem('countersign.user');
    openAt('/');
    await screen.findByTestId('demo-note');
    fireEvent.click(await screen.findByTestId('user-switcher'));
    fireEvent.click(screen.getByTestId('as-marcus'));
    await waitFor(() => expect(localStorage.getItem('countersign.user')).toBe('marcus'));
    expect(api.calls.some((c) => c.path === '/me')).toBe(false);
  });
});
