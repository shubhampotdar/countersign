// @vitest-environment jsdom
/**
 * A change to a whole setting (the merge rules, a file's default reviewers, a webhook) names what
 * it was made on: the revision, or the list as it was shown. Changed by someone else since, the
 * server refuses with 409 `changed_since_shown` and changes nothing, so nobody undoes another's
 * change without seeing it. The page then says so, shows the newest, and keeps what the person
 * changed on top of it.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { useState, type ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { WorkspaceRecord } from '../../src/shared/api/records';
import type { WorkspaceAccess } from '../../src/shared/api/members';
import { DefaultReviewers } from '../../src/web/pages/file/DefaultReviewers';
import { RulesCard } from '../../src/web/pages/workspace/RulesCard';
import { SettingsTab } from '../../src/web/pages/workspace/settings/SettingsTab';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import filePage from './fixtures/files-1.json';
import fixture from './fixtures/workspaces-1.json';
import { WORKSPACE_1 } from './fixtures/typed';

const WORDS = 'Someone changed this since you opened it.';
const CHANGED = failing(409, WORDS, { code: 'conflict', reason: 'changed_since_shown' });

function Shell({ children }: { children: ReactElement }): ReactElement {
  return (
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <KnownPeople users={bootstrap.users}>{children}</KnownPeople>
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>
  );
}

describe('the merge rules', () => {
  // the revision shown, whatever the saved workspace has reached: the tests move it to 2
  const SHOWN: WorkspaceRecord = { ...(fixture.workspace as WorkspaceRecord), settingsRevision: 1 };
  /** Elena raised the approvals needed meanwhile */
  const NEWER: WorkspaceRecord = { ...SHOWN, requiredApprovals: 2, settingsRevision: 2 };
  const SETTINGS = `/workspaces/${SHOWN.id}/settings`;

  /** The card as the settings page holds it: "saved" loads the workspace as it is now. */
  function Rules(): ReactElement {
    const [workspace, setWorkspace] = useState(SHOWN);
    return <RulesCard workspace={workspace} onSaved={() => setWorkspace(NEWER)} />;
  }

  it('name the revision shown; refused as changed, keep the person’s change on the newest', async () => {
    let n = 0;
    const api = fakeApi({
      '/bootstrap': bootstrap,
      [`/people?workspace=${SHOWN.id}&can=review`]: { items: [], nextCursor: null },
      [SETTINGS]: () => (++n === 1 ? CHANGED() : NEWER),
    });
    render(
      <Shell>
        <Rules />
      </Shell>,
    );
    const stale = screen.getByRole('checkbox', { name: /when the author adds a version/ });
    fireEvent.click(stale);
    fireEvent.click(screen.getByRole('button', { name: 'Save rules' }));
    expect(await screen.findByText(new RegExp(WORDS))).toBeTruthy();
    // the newest rules shown, Elena's change among them, and the person's own still made
    await waitFor(() =>
      expect(screen.getByRole('combobox', { name: /Required approvals/ })).toHaveProperty(
        'value',
        '2',
      ),
    );
    expect((stale as HTMLInputElement).checked).toBe(!SHOWN.dismissStaleApprovals);
    fireEvent.click(screen.getByRole('button', { name: 'Save rules' }));
    await waitFor(() => expect(n).toBe(2));
    const [first, second] = api.calls.filter((c) => c.path === SETTINGS).map((c) => c.body);
    expect(first).toMatchObject({ settingsRevision: 1 });
    expect(second).toMatchObject({
      settingsRevision: 2,
      requiredApprovals: 2,
      dismissStaleApprovals: !SHOWN.dismissStaleApprovals,
    });
  });

  /**
   * Both changed the same rule, differently: the clash is shown with both values, nothing is
   * saved until the person chooses, and what is saved is their choice on the newest revision.
   */
  it.each([
    ['yours', 3],
    ['theirs', 2],
  ] as const)('a clash on the same rule: keeping %s saves exactly that', async (keep, saved) => {
    let n = 0;
    const api = fakeApi({
      '/bootstrap': bootstrap,
      [`/people?workspace=${SHOWN.id}&can=review`]: { items: [], nextCursor: null },
      [SETTINGS]: () => (++n === 1 ? CHANGED() : NEWER),
    });
    render(
      <Shell>
        <Rules />
      </Shell>,
    );
    fireEvent.change(screen.getByRole('combobox', { name: /Required approvals/ }), {
      target: { value: '3' },
    });
    fireEvent.click(screen.getByRole('button', { name: 'Save rules' }));
    const clash = await screen.findByTestId('rules-clash');
    expect(clash.textContent).toContain('Required approvals');
    expect(screen.getByRole('button', { name: 'Save rules' })).toHaveProperty('disabled', true);
    fireEvent.click(within(clash).getByRole('button', { name: new RegExp(`Keep ${keep}`) }));
    expect(screen.queryByTestId('rules-clash')).toBeNull();
    fireEvent.click(screen.getByRole('button', { name: 'Save rules' }));
    await waitFor(() => expect(n).toBe(2));
    const second = api.calls.filter((c) => c.path === SETTINGS)[1].body;
    expect(second).toMatchObject({ settingsRevision: 2, requiredApprovals: saved });
  });
});

/** The card as the file page holds it: "changed" loads the list as it is now. */
function Reviewers({ now }: { now: string[] }): ReactElement {
  const [shown, setShown] = useState(['elena', 'marcus']);
  return (
    <DefaultReviewers
      fileId={1}
      workspaceId={1}
      reviewers={shown}
      manages
      onChanged={() => setShown(now)}
    />
  );
}

describe("a file's default reviewers", () => {
  it('name the list shown; refused as changed, show the newest list with the change waiting on it', async () => {
    const api = fakeApi({ '/bootstrap': bootstrap, '/files/1/default-reviewers': CHANGED });
    render(
      <Shell>
        <KnownPeople users={filePage.users}>
          <Reviewers now={['elena', 'marcus', 'sarah']} />
        </KnownPeople>
      </Shell>,
    );
    fireEvent.click(screen.getByRole('button', { name: /Remove Marcus/ }));
    expect(await screen.findByText(new RegExp(WORDS))).toBeTruthy();
    const card = screen.getByTestId('default-reviewers');
    await waitFor(() => expect(card.textContent).toContain(filePage.users.sarah.name));
    // the person's removal waits on the newest list, unsaved, beside what changed (rules-rebase.test.tsx)
    expect(screen.getByTestId('reviewers-changed-underneath').textContent).toContain(
      'not saved yet',
    );
    const sent = api.calls.find((c: FakeCall) => c.path === '/files/1/default-reviewers')?.body;
    expect(sent).toEqual({ reviewers: ['elena'], shownReviewers: ['elena', 'marcus'] });
  });
});

describe('a webhook', () => {
  const OWNER: WorkspaceAccess = {
    role: 'owner',
    actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
    refusals: {},
  };

  it('is paused naming the revision shown', async () => {
    const hook = {
      id: 7,
      workspaceId: 1,
      url: 'https://ci.example.com/countersign',
      description: '',
      events: ['change_request.merged'],
      active: true,
      revision: 4,
      disabledAt: null,
      disabledReason: null,
      droppedCount: 0,
      droppedSince: null,
      createdBy: 'priya',
      createdAt: '2026-12-01T09:00:00.000Z',
      lastDelivery: null,
    };
    const api = fakeApi({
      '/bootstrap': bootstrap,
      '/workspaces/1/members': { items: [], nextCursor: null },
      '/workspaces/1/invitations': { items: [], nextCursor: null, users: {} },
      '/workspaces/1/webhooks': { items: [hook], users: {} },
      '/webhooks/7': hook,
    });
    render(
      <Shell>
        <SettingsTab workspace={WORKSPACE_1.workspace} access={OWNER} onSaved={() => undefined} />
      </Shell>,
    );
    const card = await screen.findByTestId('webhooks');
    fireEvent.click(await within(card).findByRole('button', { name: 'Pause' }));
    await waitFor(() =>
      expect(api.calls.find((c) => c.path === '/webhooks/7')?.body).toEqual({
        active: false,
        revision: 4,
      }),
    );
  });
});
