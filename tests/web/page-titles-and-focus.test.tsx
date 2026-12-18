// @vitest-environment jsdom
/**
 * What a screen reader and the browser tab are told about the page: a title per page, the heading
 * focused when the person using the app changes, no way forward offered that does not exist, and
 * a failed reload said above the page instead of replacing it.
 */
import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it, vi } from 'vitest';
import { App } from '../../src/web/App';
import { request, WRITE_TIME_LIMIT_MS } from '../../src/web/api/client';
import { ADA, INSTANCE } from './instances';
import { failing, fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import workspace from './fixtures/workspaces-1.json';
import { until } from './page-clock';

function openAt(path: string): void {
  render(
    <MemoryRouter initialEntries={[path]}>
      <App />
    </MemoryRouter>,
  );
}

describe('the title of the browser tab', () => {
  it('names the page and the app, signed out and signed in', async () => {
    fakeApi({ '/instance': INSTANCE, '/me': failing(401, 'Sign in to continue.') });
    openAt('/sign-in');
    await screen.findByRole('heading', { name: 'Sign in' });
    await waitFor(() => expect(document.title).toBe('Sign in · Countersign'));
  });

  it('names the workspace being looked at', async () => {
    fakeApi({
      '/instance': INSTANCE,
      '/me': ADA,
      '/bootstrap': bootstrap,
      '/workspaces/1': workspace,
    });
    openAt('/w/1');
    await screen.findByRole('heading', { name: workspace.workspace.name });
    await waitFor(() => expect(document.title).toBe(`${workspace.workspace.name} · Countersign`));
  });
});

describe('when the person using the app changes', () => {
  it('focuses the new page’s heading, so a screen reader starts there', async () => {
    fakeApi({
      '/instance': INSTANCE,
      '/me': ADA,
      '/auth/sign-out': { ok: true },
      '/bootstrap': bootstrap,
    });
    openAt('/');
    fireEvent.click(await screen.findByRole('button', { name: /Ada Lovelace/ }));
    fireEvent.click(screen.getByRole('button', { name: 'Sign out' }));
    const heading = await screen.findByRole('heading', { name: 'Sign in' });
    await waitFor(() => expect(document.activeElement).toBe(heading));
  });
});

describe('a 404 while signed out', () => {
  it('does not offer the workspaces, which need signing in', async () => {
    fakeApi({
      '/instance': INSTANCE,
      '/me': failing(401, 'Sign in to continue.'),
      // a server mid-deploy, or a proxy in front of it, can answer anything
      '/auth/sign-in': failing(404, 'No API route for POST /auth/sign-in'),
    });
    openAt('/sign-in');
    fireEvent.change(await screen.findByLabelText('Email'), {
      target: { value: 'ada@example.com' },
    });
    fireEvent.change(screen.getByLabelText('Password'), { target: { value: 'a long password' } });
    fireEvent.click(screen.getByRole('button', { name: 'Sign in' }));
    await screen.findByText(/No API route/);
    expect(screen.queryByRole('link', { name: 'Go to your workspaces' })).toBeNull();
  });
});

describe('a page whose reload fails', () => {
  it('keeps what it showed, with the failure above it', async () => {
    let loads = 0;
    fakeApi({
      '/instance': INSTANCE,
      '/me': ADA,
      '/bootstrap': bootstrap,
      '/workspaces/1': () => {
        loads += 1;
        return loads === 1 ? workspace : failing(503, 'The server is busy.')();
      },
      // a change that runs out of time makes every page load again
      '/drafts/1/close': () => new Promise<object>(() => undefined),
    });
    vi.useFakeTimers();
    openAt('/w/1');
    // the page is loaded lazily, the machine's work: waited for without moving the faked clock
    await until(() => screen.queryByRole('heading', { name: workspace.workspace.name }) !== null);
    void request('/drafts/1/close', { method: 'POST' }).catch(() => undefined);
    await act(async () => {
      await vi.advanceTimersByTimeAsync(WRITE_TIME_LIMIT_MS);
    });
    vi.useRealTimers();
    await screen.findByText('The server is busy.');
    expect(screen.queryByRole('heading', { name: workspace.workspace.name })).not.toBeNull();
  });
});
