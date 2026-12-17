// @vitest-environment jsdom
/** More review probes for B2; a FAILING test is a reproduced finding. */
import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter, useNavigate } from 'react-router-dom';
import { useEffect, type ReactElement } from 'react';
import { describe, expect, it } from 'vitest';
import type { Me } from '../../src/shared/api/identity';
import type { InstanceInfo } from '../../src/shared/api/instance';
import { App } from '../../src/web/App';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { TEST_EVIDENCE_KEY } from './instances';
import { settle, until } from './page-clock';
import workspace from './fixtures/workspaces-1.json';

const INSTANCE: InstanceInfo = {
  name: 'Countersign',
  version: '1.0.0',
  commit: null,
  demo: false,
  setupRequired: false,
  emailEnabled: true,
  maxUploadBytes: 50_000_000,
  workspaceCreation: 'anyone',
  evidenceKey: TEST_EVIDENCE_KEY,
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
const posted = (calls: FakeCall[], path: string): FakeCall[] =>
  calls.filter((c) => c.method === 'POST' && c.path === path);

/** Lets a test move the app to another address, as a pasted link or the Back button would. */
let go: (to: string) => void = () => undefined;
function Mover(): ReactElement | null {
  const navigate = useNavigate();
  useEffect(() => {
    go = navigate;
  }, [navigate]);
  return null;
}
function openAt(path: string): void {
  render(
    <MemoryRouter initialEntries={[path]}>
      <Mover />
      <App />
    </MemoryRouter>,
  );
}

const INVITATION = {
  workspace: { id: 1, name: workspace.workspace.name },
  email: 'ada@example.com',
  role: 'reviewer',
  invitedBy: { name: 'Grace Hopper' },
  expiresAt: '2026-12-17T09:30:00.000Z',
  accountExists: true,
};

describe('P12 joining a workspace while signed in', () => {
  it('loads the list of workspaces again, so the new one is on the home page', async () => {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': ADA,
      '/bootstrap': bootstrap,
      '/invitations/lookup': INVITATION,
      '/invitations/accept': { me: ADA, workspaceId: 1 },
      '/workspaces/1': workspace,
    });
    openAt('/invite#tok-1');
    fireEvent.click(await screen.findByTestId('join'));
    await screen.findByRole('heading', { name: workspace.workspace.name });
    await until(() => api.calls.filter((c) => c.path === '/bootstrap').length >= 2);
    await settle();
    expect(api.calls.filter((c) => c.path === '/bootstrap')).toHaveLength(2);
  });
});

describe('P13 the server is busy for a moment when the app starts', () => {
  it('offers "Try again" for a 503 that explains itself', async () => {
    fakeApi({ '/instance': failing(503, 'The server is busy. Try again in a moment.') });
    openAt('/');
    await screen.findByText('The server is busy. Try again in a moment.');
    expect(screen.queryByRole('button', { name: 'Try again' })).not.toBeNull();
  });
});

describe('P14 a second token link opened in the same tab', () => {
  it('does not show the first link’s account with the second link’s token', async () => {
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': failing(401, 'Sign in to continue.'),
      '/auth/password-reset/lookup': (call: FakeCall) =>
        (call.body as { token: string }).token === 'first'
          ? { email: 'ada@example.com', expiresAt: '2026-12-17T09:30:00.000Z' }
          : new Promise(() => undefined),
    });
    openAt('/reset-password#first');
    await waitFor(() =>
      expect((screen.getByLabelText('Email') as HTMLInputElement).value).toBe('ada@example.com'),
    );
    act(() => go('/reset-password#second'));
    await waitFor(() => expect(posted(api.calls, '/auth/password-reset/lookup')).toHaveLength(2));
    // the second link is still being looked up: whose password would "Save" set?
    const email = screen.queryByLabelText('Email') as HTMLInputElement | null;
    expect(email?.value ?? '(nothing shown yet)').not.toBe('ada@example.com');
  });
});
