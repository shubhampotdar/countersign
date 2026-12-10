// @vitest-environment jsdom
/**
 * The check status in the list of change requests is words a screen reader reads and a touch user
 * sees, not an icon with a hover title (review of B3).
 */
import { render, screen } from '@testing-library/react';
import { KnownPeople } from '../../src/web/people';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { ChangeRequestSummary } from '../../src/shared/api/workspaces';
import { RequestsTab } from '../../src/web/pages/workspace/RequestsTab';
import { SessionProvider } from '../../src/web/session';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { WORKSPACE_1 } from './fixtures/typed';

const [request] = WORKSPACE_1.requests;
const TOTALS = { openRequests: 1, mergedRequests: 140, closedRequests: 0 };

function show(checks: ChangeRequestSummary['checks']): void {
  fakeApi({ '/bootstrap': bootstrap });
  render(
    <MemoryRouter>
      <SessionProvider userId="priya" account={null}>
        <KnownPeople users={bootstrap.users}>
          <RequestsTab requests={[{ ...request, status: 'open', checks }]} totals={TOTALS} />
        </KnownPeople>
      </SessionProvider>
    </MemoryRouter>,
  );
}

describe('a change request’s checks in the list', () => {
  it('says checks are failing in words', () => {
    show({ ...request.checks, total: 3, failed: 1, notRun: 0 });
    expect(screen.getByText('Checks failing')).toBeTruthy();
  });

  it('says how many checks did not run', () => {
    show({ ...request.checks, total: 3, failed: 0, notRun: 2 });
    expect(screen.getByText('2 checks did not run')).toBeTruthy();
  });

  it('says checks are passing', () => {
    show({ ...request.checks, total: 3, failed: 0, notRun: 0 });
    expect(screen.getByText('Checks passing')).toBeTruthy();
  });

  it('counts each status from the server’s totals, not from what is loaded (review of B3)', () => {
    show(request.checks);
    expect(screen.getByRole('button', { name: /Merged \(140\)/ })).toBeTruthy();
  });
});
