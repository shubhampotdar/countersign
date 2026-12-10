// @vitest-environment jsdom
/**
 * The independent review of B2: each test was a probe that reproduced a finding, and passes once
 * the finding is fixed.
 */
import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it, vi } from 'vitest';
import type { Me } from '../../src/shared/api/identity';
import { App } from '../../src/web/App';
import { request } from '../../src/web/api/client';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { ADA, INSTANCE } from './instances';

const GRACE: Me = { ...ADA, id: 'grace', name: 'Grace Hopper', email: 'grace@example.com' };

function openAt(path: string): void {
  render(
    <MemoryRouter initialEntries={[path]}>
      <App />
    </MemoryRouter>,
  );
}
const posted = (calls: FakeCall[], path: string): FakeCall[] =>
  calls.filter((c) => c.method === 'POST' && c.path === path);

async function endSession(): Promise<HTMLElement> {
  await act(async () => {
    await request('/drafts/1/close', { method: 'POST' }).catch(() => undefined);
  });
  return screen.findByRole('dialog', { name: 'Your session has ended' });
}

describe('P3 the session-ended dialog', () => {
  it('keeps the page (and what was typed) when Escape is pressed', async () => {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': ADA,
      '/bootstrap': bootstrap,
      '/drafts/1/close': failing(401, 'Your session has ended.'),
      '/auth/sign-out': { ok: true },
    });
    openAt('/');
    await screen.findByRole('heading', { name: 'Workspaces' });
    const dialog = await endSession();
    const escape = new Event('cancel', { cancelable: true });
    await act(async () => {
      dialog.dispatchEvent(escape);
      await new Promise((done) => setTimeout(done, 50));
    });
    expect({
      signedOut: posted(api.calls, '/auth/sign-out').length,
      pageStillThere: screen.queryByRole('heading', { name: 'Workspaces' }) !== null,
      onSignInPage: screen.queryByRole('heading', { name: 'Sign in' }) !== null,
    }).toEqual({ signedOut: 0, pageStillThere: true, onSignInPage: false });
  });

  it('keeps the page when the backdrop is clicked', async () => {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': ADA,
      '/bootstrap': bootstrap,
      '/drafts/1/close': failing(401, 'Your session has ended.'),
      '/auth/sign-out': { ok: true },
    });
    openAt('/');
    await screen.findByRole('heading', { name: 'Workspaces' });
    const dialog = await endSession();
    await act(async () => {
      fireEvent.mouseDown(dialog);
      await new Promise((done) => setTimeout(done, 50));
    });
    expect({
      signedOut: posted(api.calls, '/auth/sign-out').length,
      pageStillThere: screen.queryByRole('heading', { name: 'Workspaces' }) !== null,
    }).toEqual({ signedOut: 0, pageStillThere: true });
  });
});

describe('P4 signing in again as a different person', () => {
  it('does not leave the previous person’s workspaces on screen', async () => {
    let boots = 0;
    fakeApi({
      '/instance': INSTANCE,
      '/me': ADA,
      '/bootstrap': () => {
        boots += 1;
        // Ada's own list first; Grace's cannot be loaded (any failure will do)
        return boots === 1
          ? {
              ...bootstrap,
              workspaces: [{ ...bootstrap.workspaces[0], name: 'Ada’s private workspace' }],
            }
          : failing(503, 'Busy.')();
      },
      '/drafts/1/close': failing(401, 'Your session has ended.'),
      '/auth/sign-in': GRACE,
    });
    openAt('/');
    await screen.findByText('Ada’s private workspace');
    const dialog = await endSession();
    fireEvent.change(within(dialog).getByLabelText('Email'), {
      target: { value: 'grace@example.com' },
    });
    fireEvent.change(within(dialog).getByLabelText('Password'), {
      target: { value: 'the right password' },
    });
    fireEvent.click(within(dialog).getByRole('button', { name: 'Sign in' }));
    await screen.findByRole('button', { name: /Grace Hopper/ });
    await waitFor(() => expect(boots).toBe(2));
    await act(async () => new Promise((done) => setTimeout(done, 50)));
    expect({
      signedInAs: screen.getByTestId('person-menu').textContent,
      adasWorkspaceShown: screen.queryByText('Ada’s private workspace') !== null,
    }).toMatchObject({ adasWorkspaceShown: false });
  });
});

describe('P5 setup finished by someone else while the form was open', () => {
  it('offers a way to sign in', async () => {
    let asked = 0;
    fakeApi({
      // set up by someone else after this page asked
      '/instance': () => {
        asked += 1;
        return { ...INSTANCE, setupRequired: asked === 1 };
      },
      '/me': failing(401, 'Sign in to continue.'),
      '/auth/setup': failing(
        409,
        'This installation already has an administrator. Sign in instead.',
      ),
    });
    openAt('/setup');
    await screen.findByRole('heading', { name: 'Welcome to Countersign' });
    fireEvent.change(screen.getByLabelText('Your name'), { target: { value: 'Late Comer' } });
    fireEvent.change(screen.getByLabelText('Email'), { target: { value: 'late@example.com' } });
    fireEvent.change(screen.getByLabelText('Password'), {
      target: { value: 'correct horse battery' },
    });
    fireEvent.click(screen.getByRole('button', { name: 'Create account' }));
    await screen.findByText(/already has an administrator/);
    // the app asks the server again what it is, which takes a moment
    await screen.findByRole('heading', { name: 'Sign in' }).catch(() => null);
    expect({
      signInPage: screen.queryByRole('heading', { name: 'Sign in' }) !== null,
      signInLink: screen.queryByRole('link', { name: /sign in/i }) !== null,
      signInButton: screen.queryByRole('button', { name: /sign in/i }) !== null,
    }).not.toEqual({ signInPage: false, signInLink: false, signInButton: false });
  });
});

describe('P6 the invitation link the server writes', () => {
  it('opens the invitation for someone without an account', async () => {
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
    });
    openAt('/invite#tok-123');
    const heading = await screen.findByRole('heading', { level: 1, name: /^Join/ });
    expect({
      lookedUp: posted(api.calls, '/invitations/lookup').length,
      heading: heading.textContent,
    }).toEqual({ lookedUp: 1, heading: 'Join Bayview Medical Portfolio' });
  });
});

describe('P8 a ?next= that passes nextPath but names another site', () => {
  it('sends a signed-in person home instead of taking the whole app down', async () => {
    fakeApi({ '/instance': INSTANCE, '/me': ADA, '/bootstrap': bootstrap });
    let thrown: unknown = null;
    const quiet = vi.spyOn(console, 'error').mockImplementation(() => undefined);
    try {
      openAt('/sign-in?next=/%09/evil.invalid/x');
      await act(async () => new Promise((done) => setTimeout(done, 100)));
    } catch (e) {
      thrown = e;
    }
    quiet.mockRestore();
    expect({
      thrown: thrown instanceof Error ? thrown.message : thrown,
      pageShown: document.body.textContent !== '',
    }).toEqual({ thrown: null, pageShown: true });
  });
});

describe('P9 an existing account accepting an invitation that fails after sign-in', () => {
  it('does not leave the app showing "signed out" while the server holds a session', async () => {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': failing(401, 'Sign in to continue.'),
      '/invitations/lookup': {
        workspace: { id: 2, name: 'Bayview Medical Portfolio' },
        email: 'grace@example.com',
        role: 'reviewer',
        invitedBy: { name: 'Ada Lovelace' },
        expiresAt: '2026-12-17T09:30:00.000Z',
        accountExists: true,
      },
      '/auth/sign-in': GRACE,
      '/auth/sign-out': { ok: true },
      // withdrawn between the lookup and the click
      '/invitations/accept': failing(404, 'This invitation link does not work.'),
      '/bootstrap': bootstrap,
    });
    openAt('/invite#tok-123');
    await screen.findByTestId('invitation-offer');
    fireEvent.change(screen.getByLabelText('Password'), {
      target: { value: 'the right password' },
    });
    fireEvent.click(screen.getByRole('button', { name: 'Sign in and join' }));
    const alert = await screen.findByRole('alert');
    expect(alert.textContent).toContain('This invitation link does not work.');
    const serverSession =
      posted(api.calls, '/auth/sign-in').length - posted(api.calls, '/auth/sign-out').length;
    const appSaysSignedIn = screen.queryByTestId('person-menu') !== null;
    expect({ serverSession: serverSession === 1, appSaysSignedIn }).toEqual({
      serverSession: true,
      appSaysSignedIn: true,
    });
  });
});

describe('P11 the invitation page in the demo', () => {
  it('has the menu its text points to, and looks nothing up', async () => {
    const priya = { ...ADA, id: 'priya', name: 'Priya', email: null };
    const api = fakeApi({
      '/instance': { ...INSTANCE, demo: true },
      '/me': priya,
      '/bootstrap': bootstrap,
    });
    openAt('/invite#tok-123');
    await screen.findByRole('heading', { name: 'Invitations are off in the demo' });
    // the menu's code loads on its own, a moment after the page
    const menu = await screen.findByTestId('user-switcher').catch(() => null);
    expect({
      text: screen.getByText(/Pick one from the menu at the top right/) !== null,
      menuOnPage: menu !== null,
      lookups: posted(api.calls, '/invitations/lookup').length,
    }).toEqual({ text: true, menuOnPage: true, lookups: 0 });
  });
});
