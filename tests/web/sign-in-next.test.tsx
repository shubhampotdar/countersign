// @vitest-environment jsdom
/**
 * Where the sign-in page leads. After a person signs out, the next person starts afresh: the
 * address carries no `next` naming the last person's page. After a session ended and its person
 * left the page, the address keeps the page, for that person: they come back to it; someone else
 * signing in starts on their own home page, with a line saying why, not on a page they may not see.
 */
import { act, fireEvent, render, screen, within } from '@testing-library/react';
import type { ReactElement } from 'react';
import { MemoryRouter, useLocation } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import { App } from '../../src/web/App';
import { request } from '../../src/web/api/client';
import { NOT_YOUR_PAGE } from '../../src/web/identity/next';
import { failing, fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import workspace from './fixtures/workspaces-1.json';
import { ADA, INSTANCE, PRIYA } from './instances';

function Address(): ReactElement {
  const { pathname, search } = useLocation();
  return <output data-testid="address">{pathname + search}</output>;
}

function openAt(path: string): void {
  render(
    <MemoryRouter initialEntries={[path]}>
      <App />
      <Address />
    </MemoryRouter>,
  );
}

const address = (): string => screen.getByTestId('address').textContent ?? '';

async function signInAs(email: string): Promise<void> {
  fireEvent.change(await screen.findByLabelText('Email'), { target: { value: email } });
  fireEvent.change(screen.getByLabelText('Password'), { target: { value: 'the right password' } });
  fireEvent.click(screen.getByRole('button', { name: 'Sign in' }));
}

describe('after signing out', () => {
  it('the sign-in page names no page to go back to', async () => {
    fakeApi({
      '/instance': INSTANCE,
      '/me': ADA,
      '/auth/sign-out': { ok: true },
      '/bootstrap': bootstrap,
      '/workspaces/1': workspace,
    });
    openAt('/w/1');
    await screen.findByRole('heading', { name: workspace.workspace.name });
    fireEvent.click(screen.getByRole('button', { name: /Ada Lovelace/ }));
    fireEvent.click(screen.getByRole('button', { name: 'Sign out' }));
    await screen.findByRole('heading', { name: 'Sign in' });
    expect(address()).toBe('/sign-in');
  });
});

/** Ada’s session ends on /w/1, she leaves for the sign-in page, and `signsIn` signs in. */
async function endedOn(signsIn: typeof ADA): Promise<void> {
  let me: typeof ADA | null = ADA;
  fakeApi({
    '/instance': INSTANCE,
    '/me': () => me ?? failing(401, 'Sign in to continue.')(),
    '/bootstrap': bootstrap,
    '/workspaces/1': workspace,
    '/drafts/1/close': () => {
      me = null;
      return failing(401, 'Your session has ended.')();
    },
    '/auth/sign-out': { ok: true },
    '/auth/sign-in': () => {
      me = signsIn;
      return signsIn;
    },
  });
  openAt('/w/1');
  await screen.findByRole('heading', { name: workspace.workspace.name });
  await act(async () => {
    await request('/drafts/1/close', { method: 'POST' }).catch(() => undefined);
  });
  const dialog = await screen.findByRole('dialog', { name: 'Your session has ended' });
  fireEvent.click(within(dialog).getByRole('button', { name: /sign-in page/i }));
  await screen.findByRole('heading', { name: 'Sign in' });
  expect(address()).toBe('/sign-in?next=%2Fw%2F1&as=ada');
  await signInAs(signsIn.email ?? 'priya@example.com');
}

describe('after a session ended and its person left the page', () => {
  it('brings the same person back to the page', async () => {
    await endedOn(ADA);
    expect(await screen.findByRole('heading', { name: workspace.workspace.name })).toBeTruthy();
    expect(address()).toBe('/w/1');
  });

  it('takes someone else to their home page, saying why', async () => {
    await endedOn(PRIYA);
    expect((await screen.findByTestId('home-notice')).textContent).toBe(NOT_YOUR_PAGE);
    expect(address()).toBe('/');
  });
});
