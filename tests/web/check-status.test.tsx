// @vitest-environment jsdom
/**
 * A check status the app does not know yet (the engine is adding 'not-run', for a workbook too
 * large to recalculate) is said in words with the check's reason, and never counted as a pass.
 */
import { render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { ChangeRequestPageData, CheckRun } from '../../src/shared/api/change-requests';
import { ChecksCard } from '../../src/web/pages/change-request/ChecksCard';
import { ChecksCondition } from '../../src/web/pages/change-request/merge-box/conditions';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import page from './fixtures/change-requests-5.json';

const REASON = 'The workbook references too many cells to recalculate.';

/** The page's data with one more check, whose status is one this build has never seen. */
function withUnknownCheck(): ChangeRequestPageData {
  const data = page as unknown as ChangeRequestPageData;
  const [first] = data.checks;
  if (!first) throw new Error('the fixture has checks');
  const notRun = {
    ...first,
    id: 99,
    name: 'Totals still add up',
    status: 'not-run',
    summary: REASON,
    details: [],
  } as unknown as CheckRun;
  return { ...data, checks: [...data.checks, notRun] };
}

describe('a check whose status the app does not know', () => {
  it('is shown in the checks card by name, in words, with its reason, and not as passing', () => {
    fakeApi({ '/bootstrap': bootstrap });
    render(
      <MemoryRouter>
        <ToastProvider>
          <SessionProvider userId="priya" account={null}>
            <KnownPeople users={page.users}>
              <ChecksCard data={withUnknownCheck()} reload={() => undefined} />
            </KnownPeople>
          </SessionProvider>
        </ToastProvider>
      </MemoryRouter>,
    );
    const card = screen.getByTestId('checks-card');
    expect(card.textContent).toContain('Not run');
    expect(card.textContent).toContain(REASON);
    expect(card.textContent).not.toContain('all passing');
  });

  it('keeps the merge box from saying all checks passed, and gives the reason', () => {
    render(<ChecksCondition data={withUnknownCheck()} />);
    const text = document.body.textContent ?? '';
    expect(text).not.toContain('All checks passed');
    expect(text).toContain('Totals still add up');
    expect(text).toContain(REASON);
  });
});
