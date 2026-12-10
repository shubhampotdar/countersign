// @vitest-environment jsdom
/** A workspace's merge rules, saved in the shape the server accepts. */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { WorkspaceRecord } from '../../src/shared/api/records';
import { RulesCard } from '../../src/web/pages/workspace/RulesCard';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import fixture from './fixtures/workspaces-1.json';

const workspace = fixture.workspace as WorkspaceRecord;
const SETTINGS = `/workspaces/${workspace.id}/settings`;
const MEMBERS = `/workspaces/${workspace.id}/members`;
const person = (id: string) => {
  const user = bootstrap.users.find((u) => u.id === id);
  if (!user) throw new Error(id);
  return { ...user, email: `${id}@example.com` };
};
const member = (id: string, role: string) => ({
  user: person(id),
  role,
  addedAt: '2026-12-01T00:00:00.000Z',
});
const MEMBER_PAGE = {
  items: [member('priya', 'owner'), member('marcus', 'reviewer'), member('david', 'viewer')],
  nextCursor: null,
};

function renderRules(): void {
  render(
    <MemoryRouter>
      <SessionProvider userId="priya" account={null}>
        <ToastProvider>
          <RulesCard workspace={workspace} onSaved={() => undefined} />
        </ToastProvider>
      </SessionProvider>
    </MemoryRouter>,
  );
}

describe('the merge rules', () => {
  it('saves every rule under the name the server knows (A1 review: dismissStaleApprovals)', async () => {
    const api = fakeApi({ '/bootstrap': bootstrap, [SETTINGS]: workspace, [MEMBERS]: MEMBER_PAGE });
    renderRules();
    fireEvent.click(screen.getByRole('checkbox', { name: /Dismiss approvals/ }));
    fireEvent.click(screen.getByRole('button', { name: 'Save rules' }));
    await waitFor(() => expect(api.calls.some((c) => c.path === SETTINGS)).toBe(true));
    const sent = api.calls.find((c) => c.path === SETTINGS)?.body;
    expect(sent).toMatchObject({ dismissStaleApprovals: !workspace.dismissStaleApprovals });
  });

  it('offers as sign-off approver only the workspace’s members who may review (review of B3)', async () => {
    fakeApi({ '/bootstrap': bootstrap, [MEMBERS]: MEMBER_PAGE });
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
});
