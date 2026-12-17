// @vitest-environment jsdom
/** A workspace's merge rules, saved in the shape the server accepts. */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { KnownPeople } from '../../src/web/people';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { WorkspaceRecord } from '../../src/shared/api/records';
import { RulesCard } from '../../src/web/pages/workspace/RulesCard';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import fixture from './fixtures/workspaces-1.json';

const workspace = fixture.workspace as WorkspaceRecord;
const SETTINGS = `/workspaces/${workspace.id}/settings`;
/** the workspace's members who may review: the server filters them (`can=review`) */
const REVIEWERS = `/people?workspace=${workspace.id}&can=review`;
const person = (id: string) => {
  const user = bootstrap.users.find((u) => u.id === id);
  if (!user) throw new Error(id);
  return { ...user, email: `${id}@example.com` };
};
const REVIEWER_PAGE = { items: [person('priya'), person('marcus')], nextCursor: null };

function renderRules(shown: WorkspaceRecord = workspace): void {
  render(
    <MemoryRouter>
      <SessionProvider userId="priya" account={null}>
        <KnownPeople users={bootstrap.users}>
          <ToastProvider>
            <RulesCard workspace={shown} onSaved={() => undefined} />
          </ToastProvider>
        </KnownPeople>
      </SessionProvider>
    </MemoryRouter>,
  );
}

describe('the merge rules', () => {
  it('saves every rule under the name the server knows (A1 review: dismissStaleApprovals)', async () => {
    const api = fakeApi({
      '/bootstrap': bootstrap,
      [SETTINGS]: workspace,
      [REVIEWERS]: REVIEWER_PAGE,
    });
    renderRules();
    fireEvent.click(screen.getByRole('checkbox', { name: /when the author adds a version/ }));
    fireEvent.click(screen.getByRole('button', { name: 'Save rules' }));
    await waitFor(() => expect(api.calls.some((c) => c.path === SETTINGS)).toBe(true));
    const sent = api.calls.find((c) => c.path === SETTINGS)?.body;
    expect(sent).toMatchObject({ dismissStaleApprovals: !workspace.dismissStaleApprovals });
  });

  it('turns off combining edits to different sentences of one paragraph, and says what that means', async () => {
    const api = fakeApi({
      '/bootstrap': bootstrap,
      [SETTINGS]: { ...workspace, combineWords: false },
      [REVIEWERS]: REVIEWER_PAGE,
    });
    renderRules();
    const toggle = screen.getByRole('checkbox', { name: /Combine edits to different sentences/ });
    expect((toggle as HTMLInputElement).checked).toBe(true);
    expect(toggle.getAttribute('aria-describedby')).not.toBeNull();
    const hint = document.getElementById(toggle.getAttribute('aria-describedby') ?? '');
    expect(hint?.textContent).toContain('a conflict to decide');
    fireEvent.click(toggle);
    fireEvent.click(screen.getByRole('button', { name: 'Save rules' }));
    await waitFor(() => expect(api.calls.some((c) => c.path === SETTINGS)).toBe(true));
    expect(api.calls.find((c) => c.path === SETTINGS)?.body).toMatchObject({ combineWords: false });
  });

  it('offers as sign-off approver only the workspace’s members who may review (review of B3)', async () => {
    fakeApi({ '/bootstrap': bootstrap, [REVIEWERS]: REVIEWER_PAGE });
    renderRules();
    const approver = screen.getByTestId('rule-approver');
    await waitFor(() => expect(within(approver).queryByText(/Marcus Chen/)).not.toBeNull());
    const offered = within(approver)
      .getAllByRole('option')
      .map((o) => o.textContent ?? '');
    expect(offered.some((text) => text.includes('Elena'))).toBe(false);
    expect(offered.some((text) => text.includes('David'))).toBe(false);
    expect(offered.some((text) => text.includes('Priya'))).toBe(true);
  });

  it('says the stale-approval setting is about the author’s versions only (server review)', () => {
    fakeApi({ '/bootstrap': bootstrap, [REVIEWERS]: REVIEWER_PAGE });
    renderRules();
    const setting = screen.getByRole('checkbox', {
      name: 'Approvals stop counting when the author adds a version',
    });
    const help = document.getElementById(setting.getAttribute('aria-describedby') ?? '');
    expect(help?.textContent).toBe(
      'A version added by anyone else always stops approvals counting, whatever this says.',
    );
  });
});

describe('whose reports count for a required check', () => {
  const CHECKED: WorkspaceRecord = {
    ...workspace,
    requiredChecks: ['Reconciliation', 'Model lint'],
    requiredCheckReporters: { 'Model lint': 'elena' },
  };
  const MEMBERS = {
    items: [
      { user: person('elena'), role: 'owner', addedAt: '2026-12-01T00:00:00.000Z' },
      { user: person('marcus'), role: 'editor', addedAt: '2026-12-01T00:00:00.000Z' },
      { user: person('david'), role: 'reviewer', addedAt: '2026-12-01T00:00:00.000Z' },
    ],
    nextCursor: null,
  };
  const answers = (settings: unknown) => ({
    '/bootstrap': bootstrap,
    [REVIEWERS]: REVIEWER_PAGE,
    [`/workspaces/${workspace.id}/members`]: MEMBERS,
    [SETTINGS]: settings,
  });

  it('is anyone but the author, or one owner or editor, saved as the whole map', async () => {
    const api = fakeApi(answers(CHECKED));
    renderRules(CHECKED);
    const reconciliation = screen.getByRole('combobox', {
      name: 'Whose reports count for Reconciliation',
    }) as HTMLSelectElement;
    expect(reconciliation.value).toBe('');
    expect(
      (
        screen.getByRole('combobox', {
          name: 'Whose reports count for Model lint',
        }) as HTMLSelectElement
      ).value,
    ).toBe('elena');
    await waitFor(() => expect(within(reconciliation).queryByText(/Marcus Chen/)).not.toBeNull());
    const offered = within(reconciliation)
      .getAllByRole('option')
      .map((o) => o.textContent ?? '');
    expect(offered[0]).toBe('Anyone but the author');
    expect(offered.some((text) => text.includes('David'))).toBe(false);
    fireEvent.change(reconciliation, { target: { value: 'marcus' } });
    fireEvent.click(screen.getByRole('button', { name: 'Save rules' }));
    await waitFor(() =>
      expect(api.calls.find((c) => c.path === SETTINGS)?.body).toMatchObject({
        requiredCheckReporters: { Reconciliation: 'marcus', 'Model lint': 'elena' },
      }),
    );
  });

  it('drops the choice for a check no longer required', async () => {
    const api = fakeApi(answers(CHECKED));
    renderRules(CHECKED);
    fireEvent.change(screen.getByRole('textbox', { name: 'Checks that must pass' }), {
      target: { value: 'Reconciliation' },
    });
    expect(screen.queryByRole('combobox', { name: /Model lint/ })).toBeNull();
    fireEvent.click(screen.getByRole('button', { name: 'Save rules' }));
    await waitFor(() =>
      expect(api.calls.find((c) => c.path === SETTINGS)?.body).toHaveProperty(
        'requiredCheckReporters',
        {},
      ),
    );
  });

  it('shows what the server refuses on that check’s row', async () => {
    const REFUSAL = 'must be an owner or editor of this workspace';
    fakeApi(
      answers((call: FakeCall) =>
        call.method === 'PATCH'
          ? failing(400, 'Check the highlighted fields.', {
              code: 'invalid_request',
              fields: [{ path: 'requiredCheckReporters.Model lint', message: REFUSAL }],
            })()
          : CHECKED,
      ),
    );
    renderRules(CHECKED);
    fireEvent.click(screen.getByRole('button', { name: 'Save rules' }));
    const row = screen.getByRole('combobox', { name: 'Whose reports count for Model lint' });
    await waitFor(() => expect(row.getAttribute('aria-describedby')).toBeTruthy());
    expect(document.getElementById(row.getAttribute('aria-describedby') ?? '')?.textContent).toBe(
      'Must be an owner or editor of this workspace.',
    );
    expect(
      screen
        .getByRole('combobox', { name: 'Whose reports count for Reconciliation' })
        .getAttribute('aria-describedby'),
    ).toBeNull();
  });
});
