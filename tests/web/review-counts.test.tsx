// @vitest-environment jsdom
/**
 * An approval that does not count (given by someone who wrote part of the change, or to a version
 * the draft has moved on from) is shown as such, with the server's reason, never with the plain
 * approved mark. The merge box says what is missing in the server's words.
 */
import { render, screen, within } from '@testing-library/react';
import type { ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { ReviewerState } from '../../src/shared/api/change-requests';
import { ReviewActions } from '../../src/web/pages/change-request/ReviewActions';
import { Sidebar } from '../../src/web/pages/change-request/Sidebar';
import { ReviewCondition } from '../../src/web/pages/change-request/merge-box/conditions';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { CR_5 } from './fixtures/typed';

const REASON = 'Marcus Chen added a version to this draft, so their approval does not count.';
const NOT_COUNTED: ReviewerState = {
  userId: 'marcus',
  state: 'approved',
  at: '2026-12-10T09:00:00.000Z',
  body: '',
  requiredByRule: false,
  versionNumber: 2,
  versionSha: 'abcdef0123456789',
  stale: false,
  dismissedReason: null,
  counts: false,
  notCountedReason: REASON,
};
const COUNTED: ReviewerState = {
  ...NOT_COUNTED,
  userId: 'sarah',
  counts: true,
  notCountedReason: null,
};
const MISSING = 'Needs 1 more approval from someone who did not write this change.';

function show(element: ReactElement): void {
  fakeApi({ '/bootstrap': bootstrap });
  render(
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <KnownPeople users={CR_5.users}>{element}</KnownPeople>
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>,
  );
}

describe('an approval that does not count', () => {
  it('is marked as not counting, with the reason, in the reviewer list', () => {
    show(<Sidebar data={{ ...CR_5, reviewers: [NOT_COUNTED, COUNTED], approvals: 1 }} />);
    const row = screen.getByTestId('reviewer-state-marcus');
    expect(within(row).queryByText('Approved')).toBeNull();
    expect(within(row).getByText('Approval does not count')).toBeTruthy();
    expect(row.textContent).toContain(REASON);
    // one that counts keeps the plain mark
    expect(within(screen.getByTestId('reviewer-state-sarah')).getByText('Approved')).toBeTruthy();
  });

  it('names no one-person rule the server no longer has', () => {
    show(<Sidebar data={{ ...CR_5, reviewers: [NOT_COUNTED] }} />);
    expect(document.body.textContent).not.toContain('Authors cannot approve');
  });

  it('shows the server words for what is missing in the merge box', () => {
    show(
      <ReviewCondition
        data={{ ...CR_5, reviewers: [NOT_COUNTED], approvals: 0, required: 1, blockers: [MISSING] }}
      />,
    );
    expect(document.body.textContent).toContain(MISSING);
    expect(document.body.textContent).not.toContain('cannot approve their own');
  });
});

describe('your own approval in the header', () => {
  it('is not shown as approved when it does not count, and says why', () => {
    show(<ReviewActions myApproval={NOT_COUNTED} onReview={() => undefined} />);
    expect(screen.queryByTestId('you-approved')).toBeNull();
    const mark = screen.getByTestId('approval-not-counted');
    expect(mark.textContent).toContain('Your approval of version 2 does not count');
    expect(mark.textContent).toContain(REASON);
  });

  it('is shown as approved when it counts', () => {
    show(<ReviewActions myApproval={COUNTED} onReview={() => undefined} />);
    expect(screen.getByTestId('you-approved').textContent).toContain('You approved version 2');
  });
});
