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
import { ChecksCondition } from '../../src/web/pages/change-request/merge-box/conditions';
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
  counts: true,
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

/** Every row named Reconciliation, in the order shown. */
function rowsOf(): HTMLElement[] {
  return screen
    .getAllByText('Reconciliation')
    .map((name) => name.closest('.check-row') as HTMLElement);
}

describe('a reported check that does not count (server review)', () => {
  const COUNTED = { ...REPORTED, id: 91, status: 'failed' as const };
  const PASSED_BY_AUTHOR: CheckRun = {
    ...REPORTED,
    id: 92,
    status: 'passed',
    summary: 'Ties out.',
    reportedBy: CR_5.cr.authorId,
    counts: false,
  };

  it('says so, and why, beside the report that counts, and never reads as a pass', () => {
    fakeApi({ '/bootstrap': bootstrap });
    inShell(
      <ChecksCard
        data={{ ...CR_5, checks: [COUNTED, PASSED_BY_AUTHOR] }}
        reload={() => undefined}
      />,
    );
    const [counted, notCounted] = rowsOf();
    expect(counted.textContent).not.toContain('does not count');
    expect(notCounted.textContent).toContain('Does not count');
    expect(notCounted.textContent).toContain('Reported by the author of this change request');
    expect(within(notCounted).queryByRole('img', { name: 'Passed' })).toBeNull();
    expect(within(notCounted).getByRole('img', { name: 'Does not count' })).toBeTruthy();
    const card = screen.getByTestId('checks-card');
    expect(card.textContent).toContain('1 failing');
  });

  it('names the account the check is set to when someone else reported it', () => {
    fakeApi({ '/bootstrap': bootstrap });
    const fromSomeoneElse = { ...PASSED_BY_AUTHOR, reportedBy: 'priya' };
    const workspace = {
      ...CR_5.workspace,
      requiredChecks: ['Reconciliation'],
      requiredCheckReporters: { Reconciliation: 'ci-bot' },
    };
    inShell(
      <ChecksCard
        data={{ ...CR_5, workspace, checks: [fromSomeoneElse] }}
        reload={() => undefined}
      />,
    );
    const [row] = rowsOf();
    expect(row.textContent).toContain('Not from Close robot, the account this check is set to');
    // the only report does not count, so nothing is passing
    expect(screen.getByTestId('checks-card').textContent).not.toContain('all passing');
  });
});

describe('the merge box’s checks condition', () => {
  it('passes only on reports that count', () => {
    fakeApi({ '/bootstrap': bootstrap });
    const byAuthor: CheckRun = {
      ...REPORTED,
      status: 'passed',
      reportedBy: CR_5.cr.authorId,
      counts: false,
    };
    inShell(<ChecksCondition data={{ ...CR_5, checks: [byAuthor] }} />);
    expect(document.body.textContent).not.toContain('All checks passed');
    expect(document.body.textContent).toContain('No checks have run');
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
