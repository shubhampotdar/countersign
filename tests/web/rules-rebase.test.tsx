// @vitest-environment jsdom
/**
 * Must 3 of the fourth look: saving the rules never undoes another owner's change. Refused as
 * changed since shown, the form puts the person's changes on the newest rules item by item (each
 * rule, each required check, each check's reporter), says what changed underneath before they
 * save again, and shows a rule both changed differently with both values, holding Save until the
 * person chooses. The same for a file's default reviewers.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { useState, type ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { WorkspaceRecord } from '../../src/shared/api/records';
import { DefaultReviewers } from '../../src/web/pages/file/DefaultReviewers';
import { RulesCard } from '../../src/web/pages/workspace/RulesCard';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import filePage from './fixtures/files-1.json';
import fixture from './fixtures/workspaces-1.json';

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

const SHOWN: WorkspaceRecord = {
  ...(fixture.workspace as WorkspaceRecord),
  // the revision shown, whatever the saved workspace has reached: the tests move it to 2
  settingsRevision: 1,
  requiredChecks: ['Rent check'],
  requiredCheckReporters: {},
  requiredApprovals: 1,
};
const SETTINGS = `/workspaces/${SHOWN.id}/settings`;

/** The card as the settings page holds it: "saved" loads the workspace as it is now. */
function Rules({ newer }: { newer: WorkspaceRecord }): ReactElement {
  const [workspace, setWorkspace] = useState(SHOWN);
  return <RulesCard workspace={workspace} onSaved={() => setWorkspace(newer)} />;
}

/** The rules form, refused once as changed; the next save is answered with `newer`. */
function refusedOnce(newer: WorkspaceRecord): FakeCall[] {
  let n = 0;
  const api = fakeApi({
    '/bootstrap': bootstrap,
    [`/people?workspace=${SHOWN.id}&can=review`]: { items: [], nextCursor: null },
    [SETTINGS]: () => (++n === 1 ? CHANGED() : newer),
  });
  render(
    <Shell>
      <Rules newer={newer} />
    </Shell>,
  );
  return api.calls;
}

const checksBox = (): HTMLTextAreaElement =>
  screen.getByRole('textbox', { name: /Checks that must pass/ }) as HTMLTextAreaElement;
const saveButton = (): HTMLButtonElement =>
  screen.getByRole('button', { name: 'Save rules' }) as HTMLButtonElement;
const sent = (calls: FakeCall[]): unknown[] =>
  calls.filter((c) => c.path === SETTINGS).map((c) => c.body);

describe('the merge rules, changed by two owners at once', () => {
  it('David added David check, Priya added Cap check: both are kept, and Priya is told first', async () => {
    const NEWER = { ...SHOWN, requiredChecks: ['Rent check', 'David check'], settingsRevision: 2 };
    const calls = refusedOnce(NEWER);
    fireEvent.change(checksBox(), { target: { value: 'Rent check\nCap check' } });
    fireEvent.click(saveButton());
    const told = await screen.findByTestId('rules-changed-underneath');
    expect(told.textContent).toContain(WORDS);
    expect(told.textContent).toContain('“David check” added to the checks that must pass');
    expect(checksBox().value.split('\n')).toEqual(['Rent check', 'David check', 'Cap check']);
    fireEvent.click(saveButton());
    await waitFor(() => expect(sent(calls)).toHaveLength(2));
    expect(sent(calls)[1]).toMatchObject({
      settingsRevision: 2,
      requiredChecks: ['Rent check', 'David check', 'Cap check'],
    });
  });

  it('keeps another owner’s reporter for one check beside the person’s for another', async () => {
    const both = { ...SHOWN, requiredChecks: ['Rent check', 'Cap check'] };
    const NEWER = {
      ...both,
      requiredCheckReporters: { 'Rent check': 'david' },
      settingsRevision: 2,
    };
    let n = 0;
    const api = fakeApi({
      '/bootstrap': bootstrap,
      [`/people?workspace=${SHOWN.id}&can=review`]: { items: [], nextCursor: null },
      [`/workspaces/${SHOWN.id}/members`]: {
        items: bootstrap.users
          .filter((user) => user.id === 'priya')
          .map((user) => ({
            user: { ...user, email: null },
            role: 'editor',
            addedAt: '2026-12-01T09:00:00.000Z',
          })),
        nextCursor: null,
      },
      [SETTINGS]: () => (++n === 1 ? CHANGED() : NEWER),
    });
    function Both(): ReactElement {
      const [workspace, setWorkspace] = useState(both);
      return <RulesCard workspace={workspace} onSaved={() => setWorkspace(NEWER)} />;
    }
    render(
      <Shell>
        <Both />
      </Shell>,
    );
    const cap = (await screen.findByRole('combobox', {
      name: 'Whose reports count for Cap check',
    })) as HTMLSelectElement;
    await waitFor(() => expect(cap.options.length).toBeGreaterThan(1));
    fireEvent.change(cap, { target: { value: 'priya' } });
    fireEvent.click(saveButton());
    const told = await screen.findByTestId('rules-changed-underneath');
    expect(told.textContent).toContain('Reports for “Rent check” now count only from');
    fireEvent.click(saveButton());
    await waitFor(() => expect(n).toBe(2));
    expect(api.calls.filter((c) => c.path === SETTINGS)[1]?.body).toMatchObject({
      requiredCheckReporters: { 'Rent check': 'david', 'Cap check': 'priya' },
    });
  });

  it('a rule both changed differently shows both values and holds Save until one is chosen', async () => {
    const NEWER = { ...SHOWN, requiredApprovals: 2, settingsRevision: 2 };
    const calls = refusedOnce(NEWER);
    fireEvent.change(screen.getByRole('combobox', { name: /Required approvals/ }), {
      target: { value: '3' },
    });
    fireEvent.click(saveButton());
    const clash = await screen.findByTestId('rules-clash');
    expect(clash.textContent).toContain('Required approvals');
    expect(within(clash).getByRole('button', { name: /Keep yours: 3/ })).toBeTruthy();
    expect(saveButton().disabled).toBe(true);
    fireEvent.click(within(clash).getByRole('button', { name: /Keep theirs: 2/ }));
    await waitFor(() => expect(saveButton().disabled).toBe(false));
    expect(screen.queryByTestId('rules-clash')).toBeNull();
    fireEvent.click(saveButton());
    await waitFor(() => expect(sent(calls)).toHaveLength(2));
    expect(sent(calls)[1]).toMatchObject({ requiredApprovals: 2 });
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

describe("a file's default reviewers, changed by two people at once", () => {
  it('Priya removed Marcus while Sarah was added: the list keeps Sarah, says so, and saves both changes', async () => {
    let n = 0;
    const api = fakeApi({
      '/bootstrap': bootstrap,
      '/files/1/default-reviewers': () =>
        ++n === 1 ? CHANGED() : { reviewers: ['elena', 'sarah'] },
    });
    render(
      <Shell>
        <KnownPeople users={filePage.users}>
          <Reviewers now={['elena', 'marcus', 'sarah']} />
        </KnownPeople>
      </Shell>,
    );
    fireEvent.click(screen.getByRole('button', { name: /Remove Marcus/ }));
    const told = await screen.findByTestId('reviewers-changed-underneath');
    expect(told.textContent).toContain(WORDS);
    expect(told.textContent).toContain(`${filePage.users.sarah.name} added`);
    const card = screen.getByTestId('default-reviewers');
    await waitFor(() => expect(card.textContent).toContain(filePage.users.sarah.name));
    fireEvent.click(within(told).getByRole('button', { name: 'Save the list' }));
    await waitFor(() => expect(n).toBe(2));
    const bodies = api.calls
      .filter((c) => c.path === '/files/1/default-reviewers')
      .map((c) => c.body);
    expect(bodies[1]).toEqual({
      reviewers: ['elena', 'sarah'],
      shownReviewers: ['elena', 'marcus', 'sarah'],
    });
    await waitFor(() => expect(screen.queryByTestId('reviewers-changed-underneath')).toBeNull());
  });
});
