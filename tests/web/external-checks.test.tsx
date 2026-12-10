// @vitest-environment jsdom
/**
 * Checks other systems report (D20): shown beside the built-in ones with who reported them and a
 * link to the full result; the checks a workspace requires by name wait in the merge box until
 * they pass; owners name them in the rules.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { ActivityEvent } from '../../src/shared/api/records';
import { describe as describeEvent } from '../../src/web/components/timeline/describe';
import type { CheckRun, ChangeRequestPageData } from '../../src/shared/api/change-requests';
import { ChecksCard } from '../../src/web/pages/change-request/ChecksCard';
import { OpenMergeBox } from '../../src/web/pages/change-request/merge-box/OpenMergeBox';
import { RulesCard } from '../../src/web/pages/workspace/RulesCard';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { CR_5, WORKSPACE_1 } from './fixtures/typed';

const REPORTED: CheckRun = {
  id: 90,
  checkKey: 'reported:Reconciliation',
  name: 'Reconciliation',
  status: 'failed',
  summary: 'Two balances do not tie out.',
  details: [],
  runner: 'API',
  startedAt: '2026-12-09T09:00:00.000Z',
  completedAt: '2026-12-09T09:01:00.000Z',
  source: 'reported',
  detailsUrl: 'https://ci.example.com/runs/412',
  reportedBy: 'ci-bot',
};
const CI_BOT = {
  id: 'ci-bot',
  name: 'Close robot',
  title: 'Service account',
  team: 'Finance',
  initials: 'CR',
  color: '#444',
};

function inShell(element: React.ReactElement): void {
  render(
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <KnownPeople users={{ 'ci-bot': CI_BOT }}>{element}</KnownPeople>
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>,
  );
}

describe('a reported check', () => {
  it('says who reported it and links to its full result', () => {
    fakeApi({ '/bootstrap': bootstrap });
    inShell(<ChecksCard data={{ ...CR_5, checks: [REPORTED] }} reload={() => undefined} />);
    const row = screen.getByText('Reconciliation').closest('.check-row') as HTMLElement;
    expect(row.textContent).toContain('Reported by Close robot');
    const link = within(row).getByRole('link', { name: /Details/ });
    expect(link.getAttribute('href')).toBe(REPORTED.detailsUrl);
    expect(link.getAttribute('rel')).toContain('noopener');
  });
});

describe('required checks in the merge box', () => {
  it('wait there, by name, until they pass', () => {
    fakeApi({ '/bootstrap': bootstrap });
    const data: ChangeRequestPageData = {
      ...CR_5,
      expectedChecks: ['Reconciliation', 'Model lint'],
    };
    inShell(<OpenMergeBox data={data} reload={() => undefined} />);
    const waiting = screen.getByTestId('expected-checks');
    expect(waiting.textContent).toContain('Waiting for 2 required checks');
    expect(waiting.textContent).toContain('Model lint');
  });
});

describe('the rules', () => {
  it('name the checks that must pass, one per line', async () => {
    const api = fakeApi({
      '/bootstrap': bootstrap,
      '/workspaces/1/members': { items: [], nextCursor: null },
      '/workspaces/1/settings': WORKSPACE_1.workspace,
    });
    inShell(<RulesCard workspace={WORKSPACE_1.workspace} onSaved={() => undefined} />);
    fireEvent.change(screen.getByLabelText('Checks that must pass'), {
      target: { value: 'Reconciliation\n\n  Model lint  \n' },
    });
    fireEvent.click(screen.getByRole('button', { name: 'Save rules' }));
    await waitFor(() =>
      expect(api.calls.find((c) => c.path === '/workspaces/1/settings')?.body).toMatchObject({
        requiredChecks: ['Reconciliation', 'Model lint'],
      }),
    );
  });
});

describe('a reported check in the activity', () => {
  it('says which check, and its result in words', () => {
    const event: ActivityEvent = {
      id: 3,
      workspaceId: 1,
      fileId: 1,
      crId: 5,
      type: 'cr.check_reported',
      actorId: null,
      data: { name: 'Budget totals', status: 'not-run', versionId: 44 },
      createdAt: '2026-12-10T09:30:00.000Z',
    };
    render(<p>{describeEvent(event)}</p>);
    expect(document.body.textContent).toBe('Another system reported Budget totals: not run');
  });
});
