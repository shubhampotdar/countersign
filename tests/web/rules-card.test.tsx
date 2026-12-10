// @vitest-environment jsdom
/** A workspace's merge rules, saved in the shape the server accepts. */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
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

describe('the merge rules', () => {
  it('saves every rule under the name the server knows (A1 review: dismissStaleApprovals)', async () => {
    const api = fakeApi({ '/bootstrap': bootstrap, [SETTINGS]: workspace });
    render(
      <MemoryRouter>
        <SessionProvider userId="priya" account={null}>
          <ToastProvider>
            <RulesCard workspace={workspace} onSaved={() => undefined} />
          </ToastProvider>
        </SessionProvider>
      </MemoryRouter>,
    );
    fireEvent.click(screen.getByRole('checkbox', { name: /Dismiss approvals/ }));
    fireEvent.click(screen.getByRole('button', { name: 'Save rules' }));
    await waitFor(() => expect(api.calls.some((c) => c.path === SETTINGS)).toBe(true));
    const sent = api.calls.find((c) => c.path === SETTINGS)?.body;
    expect(sent).toMatchObject({ dismissStaleApprovals: !workspace.dismissStaleApprovals });
  });
});
