// @vitest-environment jsdom
/**
 * A value check that could not run because formulas were not recalculated: the checks card and the
 * merge box show the server's words (which cells, and what to do), with each cell linked to its
 * place in the changes. Which cells those are comes from the check's `details`, one finding per
 * cell, not from the words. In the merge box it is the server's one line for all such checks, not
 * a line for each.
 */
import { render, screen, within } from '@testing-library/react';
import type { ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { CheckRun } from '../../src/shared/api/change-requests';
import { ChecksCard } from '../../src/web/pages/change-request/ChecksCard';
import { ChecksCondition } from '../../src/web/pages/change-request/merge-box/conditions';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { CR_5 } from './fixtures/typed';

const STALE: CheckRun = {
  id: 95,
  checkKey: 'xlsx.balance',
  name: 'Totals still add up',
  status: 'not-run',
  summary:
    "This check could not run because 1 formula was not recalculated ('Rent Book'!B2). Open the draft in Excel, save it, and upload it as a new version.",
  details: [
    {
      location: "'Rent Book'!B2",
      sheet: 'Rent Book',
      addr: 'B2',
      message: 'This formula was not recalculated: it shows the value it had before the change.',
    },
  ],
  runner: 'Countersign',
  startedAt: '2026-12-10T09:00:00.000Z',
  completedAt: '2026-12-10T09:00:01.000Z',
  source: 'built-in',
  detailsUrl: null,
  reportedBy: null,
  counts: true,
};
const WHAT_TO_DO = 'Open the draft in Excel, save it, and upload it as a new version.';
const SECOND: CheckRun = {
  ...STALE,
  id: 96,
  checkKey: 'xlsx.formula-errors',
  name: 'No formula errors',
};
/** the server's one blocker for both */
const BLOCKER =
  "2 checks could not run because 1 formula was not recalculated ('Rent Book'!B2). Open the draft in Excel, save it, and upload it as a new version.";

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

function expectAdvice(where: HTMLElement): void {
  const cell = within(where).getByRole('link', { name: "'Rent Book'!B2" });
  expect(cell.getAttribute('href')).toBe(`/cr/${CR_5.cr.id}/changes?sheet=Rent+Book&addr=B2`);
  expect(where.textContent).toContain(WHAT_TO_DO);
}

describe('a value check not run for formulas not recalculated', () => {
  it('names the cells and says what to do, on the checks card', () => {
    show(<ChecksCard data={{ ...CR_5, checks: [STALE] }} reload={() => undefined} />);
    expectAdvice(screen.getByTestId('checks-card'));
  });

  it("in the merge box, says the server's one line for all such checks, not one for each", () => {
    show(<ChecksCondition data={{ ...CR_5, checks: [STALE, SECOND], blockers: [BLOCKER] }} />);
    expectAdvice(document.body);
    expect(document.body.textContent).toContain('2 checks could not run because');
    expect(document.body.textContent).not.toContain(STALE.summary);
    expect(document.body.textContent?.split(WHAT_TO_DO)).toHaveLength(2);
  });

  it('still lists a check that did not run for another reason by its own words', () => {
    const other = { ...STALE, id: 97, checkKey: 'xlsx.nothing-lost', summary: 'Not known.' };
    show(<ChecksCondition data={{ ...CR_5, checks: [STALE, other], blockers: [BLOCKER] }} />);
    expect(document.body.textContent).toContain(`${other.name}: Not known.`);
  });

  it('links only the cells its details list, whatever else the words name', () => {
    const other = { ...STALE, details: [] };
    show(<ChecksCard data={{ ...CR_5, checks: [other] }} reload={() => undefined} />);
    expect(screen.queryByRole('link', { name: "'Rent Book'!B2" })).toBeNull();
  });

  it('links a cell by the place its finding gives, not by reading the words', () => {
    const elsewhere = {
      ...STALE,
      details: [{ ...STALE.details[0], sheet: 'Rent Book', addr: 'C9' }],
    };
    show(<ChecksCard data={{ ...CR_5, checks: [elsewhere] }} reload={() => undefined} />);
    const cell = screen.getByRole('link', { name: "'Rent Book'!B2" });
    expect(cell.getAttribute('href')).toBe(`/cr/${CR_5.cr.id}/changes?sheet=Rent+Book&addr=C9`);
  });
});
