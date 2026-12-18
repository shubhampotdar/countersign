// @vitest-environment jsdom
/**
 * A workspace's settings: its merge rules, members and invitations. An owner (`administer`)
 * changes them; anyone else reads them with the controls left out and the reason given.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { KnownPeople } from '../../src/web/people';
import { MemoryRouter, Route, Routes } from 'react-router-dom';
import { describe, expect, it, vi } from 'vitest';
import type { Invitation } from '../../src/shared/api/invitations';
import type { Member, WorkspaceAccess } from '../../src/shared/api/members';
import { SettingsTab } from '../../src/web/pages/workspace/settings/SettingsTab';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, failing, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { WORKSPACE_1 } from './fixtures/typed';

const { workspace } = WORKSPACE_1;
const W = `/workspaces/${workspace.id}`;
const OWNER: WorkspaceAccess = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const VIEWER: WorkspaceAccess = {
  role: 'viewer',
  actions: ['read'],
  refusals: {
    administer:
      'You are a viewer in this workspace; only owners can change the settings and members of this workspace.',
  },
};

function member(id: string, name: string, role: Member['role']): Member {
  return {
    user: { id, name, title: '', team: '', initials: name.slice(0, 2), color: '#555', email: null },
    role,
    addedAt: '2026-12-01T09:00:00.000Z',
  };
}
const MEMBERS = {
  items: [member('elena', 'Elena Ruiz', 'owner'), member('priya', 'Priya Raman', 'editor')],
  nextCursor: 'next-1',
};
const MORE_MEMBERS = { items: [member('david', 'David Okafor', 'viewer')], nextCursor: null };
const INVITATION: Invitation = {
  id: 7,
  workspaceId: workspace.id,
  email: 'grace@example.com',
  role: 'reviewer',
  invitedBy: 'elena',
  createdAt: '2026-12-09T09:00:00.000Z',
  expiresAt: '2026-12-16T09:00:00.000Z',
  status: 'pending',
};

const CREATED = {
  invitation: { ...INVITATION, id: 8, email: 'alan@example.com', role: 'viewer' },
  link: 'http://127.0.0.1:4333/invite#tok-9',
};

function open(
  access: WorkspaceAccess,
  answers: Record<string, unknown> = {},
  onSaved: () => void = () => undefined,
): FakeCall[] {
  const api = fakeApi({
    '/bootstrap': bootstrap,
    [`${W}/members`]: MEMBERS,
    [`${W}/members?cursor=next-1`]: MORE_MEMBERS,
    // the same path lists invitations (GET) and makes one (POST)
    [`${W}/invitations`]: (c: FakeCall) =>
      c.method === 'POST' ? CREATED : { items: [INVITATION], nextCursor: null, users: {} },
    ...answers,
  });
  render(
    <MemoryRouter initialEntries={[`/w/${workspace.id}/settings`]}>
      <SessionProvider userId="elena" account={null}>
        <KnownPeople users={bootstrap.users}>
          <ToastProvider>
            <Routes>
              <Route path="/" element={<h1>Your workspaces</h1>} />
              <Route
                path="/w/:id/*"
                element={<SettingsTab workspace={workspace} access={access} onSaved={onSaved} />}
              />
            </Routes>
          </ToastProvider>
        </KnownPeople>
      </SessionProvider>
    </MemoryRouter>,
  );
  return api.calls;
}

describe('workspace settings, as an owner', () => {
  it('lets only owners merge when asked, sent as the server names it', async () => {
    const calls = open(OWNER, { [`${W}/settings`]: workspace });
    fireEvent.click(screen.getByRole('checkbox', { name: /Only owners can merge/ }));
    fireEvent.click(screen.getByRole('button', { name: 'Save rules' }));
    await waitFor(() =>
      expect(calls.find((c) => c.path === `${W}/settings`)?.body).toMatchObject({
        onlyOwnersMerge: !workspace.onlyOwnersMerge,
      }),
    );
  });

  it("lists every page of members and changes a member's role", async () => {
    const calls = open(OWNER, { [`${W}/members/priya`]: member('priya', 'Priya Raman', 'owner') });
    const list = await screen.findByTestId('members');
    // the section is drawn before its rows come: what is pressed is waited for
    fireEvent.click(await within(list).findByRole('button', { name: 'Show more' }));
    await within(list).findByText('David Okafor');
    fireEvent.change(within(list).getByLabelText('Role of Priya Raman'), {
      target: { value: 'owner' },
    });
    // a role is changed only once confirmed, naming the person and both roles (review of B3)
    const confirm = await screen.findByRole('dialog');
    expect(confirm.textContent).toContain('Priya Raman');
    expect(confirm.textContent).toMatch(/Editor[\s\S]*Owner/);
    expect(calls.some((c) => c.method === 'PATCH')).toBe(false);
    fireEvent.click(within(confirm).getByRole('button', { name: 'Change role' }));
    await waitFor(() =>
      expect(calls.find((c) => c.method === 'PATCH')).toMatchObject({
        path: `${W}/members/priya`,
        body: { role: 'owner' },
      }),
    );
  });

  it('loads the page’s access again after you change your own role (review of B3)', async () => {
    const onSaved = vi.fn();
    open(OWNER, { [`${W}/members/elena`]: member('elena', 'Elena Ruiz', 'viewer') }, onSaved);
    const list = await screen.findByTestId('members');
    fireEvent.change(await within(list).findByLabelText('Role of Elena Ruiz'), {
      target: { value: 'viewer' },
    });
    const confirm = await screen.findByRole('dialog');
    expect(confirm.textContent).toContain('You');
    fireEvent.click(within(confirm).getByRole('button', { name: 'Change role' }));
    await waitFor(() => expect(onSaved).toHaveBeenCalled());
  });

  it('leaves the workspace’s pages after you remove yourself (review of B3)', async () => {
    open(OWNER, { [`${W}/members/elena`]: { ok: true } });
    const list = await screen.findByTestId('members');
    fireEvent.click(await within(list).findByRole('button', { name: 'Remove Elena Ruiz' }));
    fireEvent.click(await screen.findByRole('button', { name: 'Remove' }));
    expect(await screen.findByRole('heading', { name: 'Your workspaces' })).toBeTruthy();
  });

  it('puts focus on the members heading once a removed member’s row is gone (review of B3)', async () => {
    let removed = false;
    open(OWNER, {
      [`${W}/members`]: () => (removed ? { items: [MEMBERS.items[0]], nextCursor: null } : MEMBERS),
      [`${W}/members/priya`]: () => {
        removed = true;
        return { ok: true };
      },
    });
    const list = await screen.findByTestId('members');
    const trigger = await within(list).findByRole('button', { name: 'Remove Priya Raman' });
    trigger.focus();
    fireEvent.click(trigger);
    fireEvent.click(await screen.findByRole('button', { name: 'Remove' }));
    await waitFor(() => expect(within(list).queryByText('Priya Raman')).toBeNull());
    await waitFor(() =>
      expect(document.activeElement).toBe(within(list).getByRole('heading', { name: 'Members' })),
    );
  });

  it('puts focus on the invitations heading once a withdrawn invitation is gone (review of B4)', async () => {
    let withdrawn = false;
    open(OWNER, {
      [`${W}/invitations`]: () => ({
        items: withdrawn ? [] : [INVITATION],
        nextCursor: null,
        users: {},
      }),
      [`/invitations/${INVITATION.id}`]: () => {
        withdrawn = true;
        return { ok: true };
      },
    });
    const button = await screen.findByRole('button', {
      name: `Withdraw the invitation to ${INVITATION.email}`,
    });
    button.focus();
    fireEvent.click(button);
    await waitFor(() => expect(document.activeElement?.textContent).toBe('Invitations'));
  });

  it("says plainly why the last owner can't be removed", async () => {
    open(OWNER, {
      [`${W}/members/elena`]: failing(409, 'A workspace needs at least one owner.'),
    });
    const list = await screen.findByTestId('members');
    fireEvent.click(await within(list).findByRole('button', { name: 'Remove Elena Ruiz' }));
    fireEvent.click(await screen.findByRole('button', { name: 'Remove' }));
    expect(await screen.findByText('A workspace needs at least one owner.')).toBeTruthy();
  });

  it('invites someone and shows the link once, to pass on', async () => {
    const calls = open(OWNER);
    const invitations = await screen.findByTestId('invitations');
    expect(await within(invitations).findByText('grace@example.com')).toBeTruthy();
    fireEvent.change(screen.getByLabelText('Email'), { target: { value: 'Alan@Example.com' } });
    fireEvent.change(screen.getByLabelText('Role'), { target: { value: 'viewer' } });
    fireEvent.click(screen.getByRole('button', { name: 'Invite' }));
    const link = await screen.findByLabelText('Invitation link');
    expect((link as HTMLInputElement).value).toBe(CREATED.link);
    expect(calls.find((c) => c.method === 'POST')?.body).toEqual({
      email: 'alan@example.com',
      role: 'viewer',
    });
  });
});

describe('workspace settings, as a viewer', () => {
  it('shows the rules and members read-only, without invitations, and says why', async () => {
    const calls = open(VIEWER);
    const list = await screen.findByTestId('members');
    expect(await within(list).findByText('Priya Raman')).toBeTruthy();
    expect(within(list).queryByLabelText('Role of Priya Raman')).toBeNull();
    expect(within(list).queryByRole('button', { name: /Remove/ })).toBeNull();
    expect(screen.queryByRole('button', { name: 'Save rules' })).toBeNull();
    // disabled by its fieldset, which `:disabled` sees and the `disabled` property does not
    expect(
      screen.getByRole('checkbox', { name: /Only owners can merge/ }).matches(':disabled'),
    ).toBe(true);
    expect(screen.queryByTestId('invitations')).toBeNull();
    expect(screen.getByTestId('role-note').textContent).toContain('You are a viewer');
    // nothing an owner alone may see is even asked for
    expect(calls.some((c) => c.path.includes('/invitations'))).toBe(false);
  });
});
