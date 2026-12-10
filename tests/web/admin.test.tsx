// @vitest-environment jsdom
/** Instance administration: people, the audit log, every workspace, and the instance's settings. */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { AdminUser, AdminWorkspace, AuditEvent } from '../../src/shared/api/admin';
import { App } from '../../src/web/App';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { ADA, INSTANCE } from './instances';

function openAt(path: string, answers: Record<string, unknown>, me = ADA): FakeCall[] {
  const api = fakeApi({ '/instance': INSTANCE, '/me': me, '/bootstrap': bootstrap, ...answers });
  render(
    <MemoryRouter initialEntries={[path]}>
      <App />
    </MemoryRouter>,
  );
  return api.calls;
}
const find = (calls: FakeCall[], method: string, path: string): FakeCall | undefined =>
  calls.find((c) => c.method === method && c.path === path);

const GRACE: AdminUser = {
  id: 'u-grace',
  name: 'Grace Hopper',
  title: '',
  team: '',
  initials: 'GH',
  color: '#555',
  email: 'grace@example.com',
  role: 'member',
  canSignIn: false,
  workspaces: 1,
  createdAt: '2026-12-01T09:00:00.000Z',
};
const ADA_ROW: AdminUser = {
  ...GRACE,
  id: 'ada',
  name: 'Ada Lovelace',
  email: ADA.email,
  role: 'admin',
  canSignIn: true,
};
const EVENT: AuditEvent = {
  id: 1,
  at: '2026-12-10T09:00:00.000Z',
  actor: { id: 'ada', name: 'Ada Lovelace' },
  action: 'role-changed',
  target: { type: 'account', id: 'u-grace', label: 'grace@example.com' },
  workspaceId: null,
  address: '127.0.0.1',
  requestId: 'req-1',
  detail: { role: 'admin' },
};
const CLOSED_FUND: AdminWorkspace = {
  id: 3,
  name: 'Fund II',
  createdAt: '2026-11-01T09:00:00.000Z',
  owners: [],
  members: 4,
  yourRole: null,
};

describe('administration', () => {
  it('is for administrators only, and asks the server nothing otherwise', async () => {
    const calls = openAt('/admin', {}, { ...ADA, role: 'member' });
    expect(await screen.findByText(/for the administrators of this instance/)).toBeTruthy();
    expect(calls.some((c) => c.path.startsWith('/admin'))).toBe(false);
  });

  it('makes an account and shows the link to choose its password once', async () => {
    const calls = openAt('/admin', {
      '/admin/users': (c: FakeCall) =>
        c.method === 'POST'
          ? { user: GRACE, link: 'http://127.0.0.1:4333/reset-password#tok-1' }
          : { items: [ADA_ROW], nextCursor: null },
    });
    await screen.findByText('Ada Lovelace', { selector: '.bold' });
    fireEvent.change(screen.getByLabelText('Name'), { target: { value: 'Grace Hopper' } });
    fireEvent.change(screen.getByLabelText('Email'), { target: { value: 'grace@example.com' } });
    fireEvent.click(screen.getByRole('button', { name: 'Make account' }));
    expect(
      ((await screen.findByLabelText('Link to choose a password')) as HTMLInputElement).value,
    ).toBe('http://127.0.0.1:4333/reset-password#tok-1');
    expect(find(calls, 'POST', '/admin/users')?.body).toEqual({
      name: 'Grace Hopper',
      email: 'grace@example.com',
      role: 'member',
    });
  });

  it("says why the last administrator can't become a member", async () => {
    openAt('/admin', {
      '/admin/users': { items: [ADA_ROW, GRACE], nextCursor: null },
      '/admin/users/ada': failing(409, 'The instance needs at least one administrator.'),
    });
    const role = await screen.findByLabelText('Instance role of Ada Lovelace');
    fireEvent.change(role, { target: { value: 'member' } });
    expect(await screen.findByText('The instance needs at least one administrator.')).toBeTruthy();
  });

  it('makes a password reset link and ends someone’s access', async () => {
    const calls = openAt('/admin', {
      '/admin/users': { items: [ADA_ROW, GRACE], nextCursor: null },
      '/admin/users/u-grace/password-reset': {
        link: 'http://127.0.0.1:4333/reset-password#tok-2',
        expiresAt: '2026-12-11T09:00:00.000Z',
      },
      '/admin/users/u-grace/end-access': { sessions: 2, tokens: 1 },
    });
    fireEvent.click(
      await screen.findByRole('button', { name: 'Password reset link for Grace Hopper' }),
    );
    fireEvent.click(await screen.findByRole('button', { name: 'Make link' }));
    expect(
      ((await screen.findByLabelText('Password reset link')) as HTMLInputElement).value,
    ).toContain('tok-2');
    fireEvent.click(screen.getByRole('button', { name: 'Done' }));
    fireEvent.click(screen.getByRole('button', { name: 'End access for Grace Hopper' }));
    fireEvent.click(await screen.findByRole('button', { name: 'End access' }));
    expect(
      await screen.findByText('Ended 2 sessions and 1 API token of Grace Hopper'),
    ).toBeTruthy();
    expect(find(calls, 'POST', '/admin/users/u-grace/end-access')).toBeTruthy();
  });

  it('reads the audit log by action and exports what is shown', async () => {
    const calls = openAt('/admin/audit', {
      '/admin/audit': { items: [EVENT], nextCursor: null },
      '/admin/audit?action=role-changed': { items: [EVENT], nextCursor: null },
    });
    const log = await screen.findByTestId('audit-log');
    expect(await within(log).findByText('Instance role changed')).toBeTruthy();
    expect(within(log).getByText(/grace@example.com/)).toBeTruthy();
    fireEvent.change(screen.getByLabelText('Action'), { target: { value: 'role-changed' } });
    await waitFor(() =>
      expect(find(calls, 'GET', '/admin/audit?action=role-changed')).toBeTruthy(),
    );
    expect(screen.getByRole('link', { name: /Export as CSV/ }).getAttribute('href')).toBe(
      '/api/admin/audit/export?action=role-changed',
    );
  });

  it('makes an administrator an owner of a workspace they are not in', async () => {
    const calls = openAt('/admin/workspaces', {
      '/admin/workspaces': { items: [CLOSED_FUND], nextCursor: null },
      '/admin/workspaces/3/claim': {
        user: { ...GRACE, email: null },
        role: 'owner',
        addedAt: EVENT.at,
      },
    });
    fireEvent.click(await screen.findByRole('button', { name: 'Become an owner of Fund II' }));
    fireEvent.click(await screen.findByRole('button', { name: 'Become an owner' }));
    await waitFor(() => expect(find(calls, 'POST', '/admin/workspaces/3/claim')).toBeTruthy());
  });

  it('lets only administrators create workspaces when set so', async () => {
    const calls = openAt('/admin/settings', {
      '/admin/settings': (c: FakeCall) =>
        c.method === 'PATCH' ? { workspaceCreation: 'admins' } : { workspaceCreation: 'anyone' },
    });
    fireEvent.click(await screen.findByRole('radio', { name: /Administrators only/ }));
    fireEvent.click(screen.getByRole('button', { name: 'Save settings' }));
    await waitFor(() =>
      expect(find(calls, 'PATCH', '/admin/settings')?.body).toEqual({
        workspaceCreation: 'admins',
      }),
    );
  });
});
