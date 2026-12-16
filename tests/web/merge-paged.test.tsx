// @vitest-environment jsdom
/**
 * A merge with more conflicts than one page shows. The decisions made on every page are kept,
 * sent with each preview and counted toward what is left to decide; Merge waits for the preview's
 * word on all of them, not only the page on screen. Turning the page works from the keyboard and
 * is said. A conflict the preview cut short says so, holds its choices, and is fetched whole
 * before anything can be chosen or typed by it.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { MergeConflict, ShownConflict } from '../../src/shared/api/engine';
import { App } from '../../src/web/App';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import { INSTANCE, PRIYA } from './instances';
import { forDecisions, type PreviewParts } from './merge-preview-answer';

const OWNER = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};

function cell(n: number): MergeConflict {
  return {
    id: `cell|Inputs|A${n}`,
    kind: 'cell',
    sheet: 'Inputs',
    location: `A${n}`,
    description: `Both changed A${n}.`,
    base: { exists: true, text: '1' },
    main: { exists: true, text: '2' },
    branch: { exists: true, text: '3' },
    options: [],
    allowCustom: true,
  };
}

const ALL = Array.from({ length: 60 }, (_, i) => cell(i + 1));
const PAGE = 50;

const BASE: Omit<PreviewParts, 'conflicts'> = {
  mainVersionId: 50,
  draftVersionId: 60,
  mainMoved: true,
  checkingMergedFile: false,
  unresolved: 0,
  stats: null,
  notCarried: null,
  impact: null,
  writer: null,
  interactions: null,
  blockers: [],
  approvals: 1,
  required: 1,
  rule: null,
  notices: [],
};

interface Sent {
  resolutions?: Record<string, string>;
  conflictsFrom?: number;
}

/** The server's preview: one page of `conflicts`, counting the decisions on all of them. */
function pagedPreview(conflicts: readonly ShownConflict[]): (call: FakeCall) => unknown {
  return (call) => {
    const { resolutions = {}, conflictsFrom = 0 } = (call.body ?? {}) as Sent;
    const decided = conflicts.filter((c) => c.id in resolutions).length;
    return forDecisions(
      {
        ...BASE,
        conflicts: conflicts.slice(conflictsFrom, conflictsFrom + PAGE),
        conflictsFrom,
        conflictCount: conflicts.length,
        decided,
        unresolved: conflicts.length - decided,
      },
      resolutions,
    );
  };
}

function open(answers: Record<string, unknown>): FakeCall[] {
  const { calls } = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/change-requests/5': { ...crFixture, access: OWNER },
    ...answers,
  });
  render(
    <MemoryRouter initialEntries={['/cr/5/merge']}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  return calls;
}

const previews = (calls: FakeCall[]): Sent[] =>
  calls.filter((c) => c.path === '/change-requests/5/merge-preview').map((c) => c.body as Sent);

const cards = (): HTMLElement[] => screen.getAllByTestId('conflict');

const held = (testId: string): boolean =>
  screen.getByTestId(testId).getAttribute('aria-disabled') === 'true';

describe('a merge with more conflicts than one page', () => {
  it('shows one page, numbered among all, and counts against all of them', async () => {
    open({ '/change-requests/5/merge-preview': pagedPreview(ALL) });
    await screen.findAllByTestId('conflict');
    expect(cards()).toHaveLength(50);
    expect(screen.getByTestId('conflicts-shown').textContent).toBe('Conflicts 1–50 of 60');
    expect(screen.getByTestId('decided-count').textContent).toBe('0 of 60 decided');
    expect(held('conflicts-previous-top')).toBe(true);
    expect(held('conflicts-next-top')).toBe(false);
  });

  it('keeps and sends a decision from the first page on the second, and counts it', async () => {
    const calls = open({ '/change-requests/5/merge-preview': pagedPreview(ALL) });
    await screen.findAllByTestId('conflict');
    fireEvent.click(within(cards()[0]).getByTestId('choose-branch'));
    await waitFor(() =>
      expect(screen.getByTestId('decided-count').textContent).toBe('1 of 60 decided'),
    );
    fireEvent.click(screen.getByTestId('conflicts-next-bottom'));
    await waitFor(() =>
      expect(screen.getByTestId('conflicts-shown').textContent).toBe('Conflicts 51–60 of 60'),
    );
    expect(previews(calls).at(-1)).toEqual({
      resolutions: { 'cell|Inputs|A1': 'branch' },
      conflictsFrom: 50,
    });
    expect(cards()).toHaveLength(10);
    expect(within(cards()[0]).getByText('51')).toBeTruthy();
    expect(screen.getByTestId('decided-count').textContent).toBe('1 of 60 decided');
    fireEvent.click(within(cards()[0]).getByTestId('choose-main'));
    await waitFor(() =>
      expect(previews(calls).at(-1)?.resolutions).toEqual({
        'cell|Inputs|A1': 'branch',
        'cell|Inputs|A51': 'main',
      }),
    );
    expect(screen.getByTestId('decided-count').textContent).toBe('2 of 60 decided');
  });

  it('holds Merge while conflicts on another page are undecided, and says where they are', async () => {
    open({ '/change-requests/5/merge-preview': pagedPreview(ALL) });
    await screen.findAllByTestId('conflict');
    fireEvent.click(screen.getByTestId('conflicts-next-top'));
    await waitFor(() => expect(cards()).toHaveLength(10));
    for (const card of cards()) fireEvent.click(within(card).getByTestId('choose-main'));
    await waitFor(() =>
      expect(screen.getByTestId('decided-count').textContent).toBe('10 of 60 decided'),
    );
    expect(held('complete-merge')).toBe(true);
    fireEvent.click(screen.getByTestId('complete-merge'));
    expect(screen.getByTestId('merge-held-why').textContent?.trim()).toBe(
      'Decide 50 more conflicts first (all on other pages).',
    );
  });

  it('lets Merge go once the preview says every page is decided and ready', async () => {
    open({ '/change-requests/5/merge-preview': pagedPreview(ALL) });
    await screen.findAllByTestId('conflict');
    for (const card of cards()) fireEvent.click(within(card).getByTestId('choose-main'));
    await waitFor(() =>
      expect(screen.getByTestId('decided-count').textContent).toBe('50 of 60 decided'),
    );
    expect(held('complete-merge')).toBe(true);
    fireEvent.click(screen.getByTestId('conflicts-next-top'));
    await waitFor(() => expect(cards()).toHaveLength(10));
    for (const card of cards()) fireEvent.click(within(card).getByTestId('choose-branch'));
    await waitFor(() => expect(held('complete-merge')).toBe(false));
    expect(screen.getByTestId('decided-count').textContent).toBe('60 of 60 decided');
  });

  it('turns from the keyboard, says the page it fetches, and moves focus to the new page', async () => {
    open({ '/change-requests/5/merge-preview': pagedPreview(ALL) });
    await screen.findAllByTestId('conflict');
    const next = screen.getByTestId('conflicts-next-top');
    expect(next.tagName).toBe('BUTTON');
    next.focus();
    fireEvent.click(next);
    expect(screen.getByTestId('conflicts-turning').textContent).toBe(
      'Fetching Conflicts 51–60 of 60…',
    );
    await waitFor(() => expect(document.activeElement).toBe(screen.getByTestId('conflicts-shown')));
    expect(document.activeElement?.textContent).toBe('Conflicts 51–60 of 60');
    expect(screen.getByTestId('conflicts-turning').textContent).toBe('');
  });
});

const LONG = `${'x'.repeat(1999)}…`;
const WHOLE_TEXT = 'x'.repeat(2500);
const WHOLE_PATH = `/change-requests/5/conflicts/${encodeURIComponent('cell|Inputs|A1')}`;
const CUT: ShownConflict = {
  ...cell(1),
  main: { exists: true, text: LONG },
  clipped: true,
};

describe('a conflict cut short', () => {
  it('says so, and nothing can be chosen or typed by it until it is shown whole', async () => {
    open({
      '/change-requests/5/merge-preview': pagedPreview([CUT]),
      [WHOLE_PATH]: {
        state: 'open',
        mainVersionId: 50,
        draftVersionId: 60,
        conflict: { ...cell(1), main: { exists: true, text: WHOLE_TEXT } },
      },
    });
    const card = await screen.findByTestId('conflict');
    expect(within(card).getByTestId('conflict-cut-short').textContent).toContain('cut short');
    fireEvent.click(within(card).getByTestId('choose-main'));
    expect(within(card).getByTestId('choose-main').getAttribute('aria-pressed')).toBeNull();
    const box = within(card).getByTestId('custom-input');
    expect(box.hasAttribute('readonly')).toBe(true);
    fireEvent.click(within(card).getByTestId('show-whole'));
    await waitFor(() => expect(within(card).queryByTestId('conflict-cut-short')).toBeNull());
    expect(within(card).getByText(WHOLE_TEXT)).toBeTruthy();
    fireEvent.click(within(card).getByTestId('choose-main'));
    expect(within(card).getByTestId('choose-main').getAttribute('aria-pressed')).toBe('true');
    expect(box.hasAttribute('readonly')).toBe(false);
  });

  it('gone when asked for whole: says it changed and compares again', async () => {
    const calls = open({
      '/change-requests/5/merge-preview': pagedPreview([CUT]),
      [WHOLE_PATH]: failing(404, 'No such conflict.'),
    });
    const card = await screen.findByTestId('conflict');
    const asked = previews(calls).length;
    fireEvent.click(within(card).getByTestId('show-whole'));
    await waitFor(() =>
      expect(within(card).getByRole('alert').textContent).toContain('changed since this page'),
    );
    await waitFor(() => expect(previews(calls).length).toBeGreaterThan(asked));
    expect(within(card).getByTestId('conflict-cut-short')).toBeTruthy();
  });
});
