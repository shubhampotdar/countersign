// @vitest-environment jsdom
/** The requests list's filter, and the merge box's two buttons (review of B1). */
import { act, cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { KnownPeople } from '../../src/web/people';
import { useState, type ReactElement } from 'react';
import { MemoryRouter, useLocation } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { ChangeRequestSummary } from '../../src/shared/api/workspaces';
import { OpenMergeBox } from '../../src/web/pages/change-request/merge-box/OpenMergeBox';
import type { ChangeRequestPageData } from '../../src/shared/api/change-requests';
import { RequestsTab } from '../../src/web/pages/workspace/RequestsTab';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { fakeApi, notYet, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import { unavailable } from './unavailable';
import { totalsOf } from './fixtures/typed';

const summary = (id: number, status: ChangeRequestSummary['status']): ChangeRequestSummary =>
  ({
    id,
    number: id,
    title: `Request ${id}`,
    status,
    authorId: 'priya',
    createdAt: '2026-12-01T10:00:00.000Z',
    file: { id: 1, name: 'Model.xlsx', kind: 'xlsx' },
    diff: { counts: null },
    checks: { total: 0, failed: 0, notRun: 0 },
    approvals: 0,
    required: 1,
    comments: 0,
  }) as unknown as ChangeRequestSummary;

const REQUESTS = [summary(1, 'open'), summary(2, 'merged'), summary(3, 'closed')];

function Where(): ReactElement {
  return <output data-testid="where">{useLocation().search}</output>;
}

/** Where the page went, by path. */
function Path(): ReactElement {
  return <output data-testid="where">{useLocation().pathname}</output>;
}

/** The workspace page's tabs, reduced to showing the requests or not. */
function Tabs(): ReactElement {
  const [onRequests, setOnRequests] = useState(true);
  return (
    <>
      <button type="button" onClick={() => setOnRequests((was) => !was)}>
        switch tab
      </button>
      {onRequests ? <RequestsTab requests={REQUESTS} totals={totalsOf(REQUESTS)} /> : null}
      <Where />
    </>
  );
}

/** The pages' surroundings: an address, and a session for the people's names. */
function openAt(path: string, page: ReactElement): void {
  fakeApi({ '/bootstrap': bootstrap });
  render(
    <MemoryRouter initialEntries={[path]}>
      <SessionProvider userId="priya" account={null}>
        <KnownPeople users={bootstrap.users}>{page}</KnownPeople>
      </SessionProvider>
    </MemoryRouter>,
  );
}

describe('the requests filter', () => {
  it('is kept in the address, so leaving the tab and coming back keeps it', () => {
    openAt('/workspaces/1', <Tabs />);
    fireEvent.click(screen.getByRole('button', { name: /^Merged/ }));
    expect(screen.getByTestId('where').textContent).toBe('?status=merged');
    fireEvent.click(screen.getByText('switch tab'));
    fireEvent.click(screen.getByText('switch tab'));
    expect(screen.getByRole('button', { name: /^Merged/ }).getAttribute('aria-pressed')).toBe(
      'true',
    );
    expect(screen.getByText('Request 2')).toBeTruthy();
  });

  it('opens on the filter a link names', () => {
    openAt(
      '/workspaces/1?status=closed',
      <RequestsTab requests={REQUESTS} totals={totalsOf(REQUESTS)} />,
    );
    expect(screen.getByText('Request 3')).toBeTruthy();
    expect(screen.queryByText('Request 1')).toBeNull();
  });
});

describe('the merge box', () => {
  it('does not say "Merging…" while the request is being closed', async () => {
    let answer: () => void = notYet;
    fakeApi({ '/change-requests/5/close': () => new Promise((done) => (answer = () => done({}))) });
    const data = {
      ...crFixture,
      // merged from this box: a document whose Main has not moved
      merge: { mainMoved: false, conflicts: 0, mainVersionsSince: 0 },
      // the author's own request, which they may close
      access: { role: 'editor', actions: ['read', 'comment', 'review', 'contribute', 'merge'] },
    } as unknown as ChangeRequestPageData;
    render(
      <MemoryRouter>
        <ToastProvider>
          <OpenMergeBox data={data} reload={() => undefined} />
        </ToastProvider>
      </MemoryRouter>,
    );
    fireEvent.click(screen.getByRole('button', { name: 'Close request' }));
    await waitFor(() =>
      expect(unavailable(screen.getByRole('button', { name: /Closing/ }))).toBe(true),
    );
    expect(screen.getByTestId('merge-button').textContent).not.toMatch(/Merging/);
    await act(async () => answer());
  });
});

const openBox = (kind: 'docx' | 'xlsx', mainMoved: boolean): FakeCall[] => {
  const api = fakeApi({ '/change-requests/5/merge': { ...crFixture.main, id: 52, number: 4 } });
  const data = {
    ...crFixture,
    file: { ...crFixture.file, kind },
    merge: { mainMoved, conflicts: 0, mainVersionsSince: mainMoved ? 2 : 0 },
    blockers: [],
  } as unknown as ChangeRequestPageData;
  render(
    <MemoryRouter initialEntries={['/cr/5']}>
      <ToastProvider>
        <OpenMergeBox data={data} reload={() => undefined} />
        <Path />
      </ToastProvider>
    </MemoryRouter>,
  );
  return api.calls;
};

describe('a document merge that may combine paragraphs (fifteenth look, must 2)', () => {
  it('Main moved: says paragraphs may be combined and takes the person to the merge page, never merging first', () => {
    const calls = openBox('docx', true);
    expect(screen.queryByTestId('merge-button')).toBeNull();
    expect(screen.getByTestId('merge-box').textContent).toContain(
      'Paragraphs both sides changed may be combined',
    );
    fireEvent.click(screen.getByTestId('review-merge'));
    expect(screen.getByTestId('where').textContent).toBe('/cr/5/merge');
    expect(calls.filter((c) => c.path === '/change-requests/5/merge')).toHaveLength(0);
  });

  it('Main has not moved, or a workbook: merged from here as before', () => {
    openBox('docx', false);
    expect(screen.getByTestId('merge-button')).toBeTruthy();
    cleanup();
    openBox('xlsx', true);
    expect(screen.getByTestId('merge-button')).toBeTruthy();
  });
});
