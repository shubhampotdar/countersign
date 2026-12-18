// @vitest-environment jsdom
/**
 * The merge page when something changed under it. A merge names the versions of Main and of the
 * draft its preview was worked out on, never newer ones the page has heard of: the server refuses
 * it if either moved. Then the preview is asked for again at once; a decision is kept only where
 * its conflict still has the same sides, any other is dropped, named, and focus lands on the first
 * to decide again. The request closed elsewhere: the page loads again and no "Complete merge" is
 * left to press.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { describe, expect, it } from 'vitest';
import type { FakeCall } from './fake-api';
import type { MergeConflict } from '../../src/shared/api/engine';
import { App } from '../../src/web/App';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import { INSTANCE, PRIYA } from './instances';
import { previewAnswer, type PreviewParts } from './merge-preview-answer';

const OWNER = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const RATE: MergeConflict = {
  id: 'item|Assumptions|name:Cap',
  kind: 'item',
  sheet: 'Assumptions',
  location: 'name:Cap',
  label: 'Name Cap',
  description: 'Both changed what the name Cap points at.',
  base: { exists: true, text: '6.00%' },
  main: { exists: true, text: '6.10%' },
  branch: { exists: true, text: '6.25%' },
  options: [
    { key: 'main', label: 'Keep Main’s value' },
    { key: 'branch', label: 'Use the draft’s value' },
  ],
  allowCustom: false,
};
const OTHER: MergeConflict = {
  ...RATE,
  id: 'item|Assumptions|name:Exit',
  location: 'name:Exit',
  label: 'Name Exit',
};

/** Main and the draft as the first preview saw them, and Main after another merge. */
const SEEN = { mainVersionId: 50, draftVersionId: 60 };
const NEWER = { mainVersionId: 51, draftVersionId: 60 };

function previewOf(conflicts: MergeConflict[], on = SEEN): PreviewParts {
  return {
    ...on,
    mainMoved: true,
    combineWords: null,
    checkingMergedFile: false,
    conflicts,
    unresolved: conflicts.length,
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
}

function open(answers: Record<string, unknown>): FakeCall[] {
  const api = fakeApi({
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/change-requests/5': { ...crFixture, access: OWNER },
    ...answers,
    // each preview answers for the decisions the page sent, as the server does
    '/change-requests/5/merge-preview': previewAnswer(
      answers['/change-requests/5/merge-preview'] as
        PreviewParts | ((call: FakeCall) => PreviewParts | Response),
    ),
  });
  render(
    <MemoryRouter initialEntries={['/cr/5/merge']}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  return api.calls;
}

const MOVED = 'Main changed while you were deciding.';
const merges = (calls: FakeCall[]): unknown[] =>
  calls.filter((c) => c.path === '/change-requests/5/merge').map((c) => c.body);

/** A merge refused because Main moved, once; the preview after it is worked out on the newer Main. */
function mainMovesOnFirstMerge(before: MergeConflict[], after: MergeConflict[]): FakeCall[] {
  let moved = false;
  let refused = false;
  return open({
    '/change-requests/5/merge-preview': () => (moved ? previewOf(after, NEWER) : previewOf(before)),
    '/change-requests/5/merge': () => {
      moved = true;
      if (refused) return { ...crFixture.main, id: 52, number: 4 };
      refused = true;
      return failing(409, MOVED, { code: 'conflict', reason: 'main_moved' })();
    },
  });
}

const merge = (): HTMLButtonElement => screen.getByTestId('complete-merge') as HTMLButtonElement;

describe('merging after Main moved', () => {
  it('names the versions its preview was worked out on', async () => {
    const calls = open({
      '/change-requests/5/merge-preview': previewOf([RATE]),
      '/change-requests/5/merge': { ...crFixture.main, id: 52, number: 4 },
    });
    fireEvent.click(await screen.findByTestId('option-branch'));
    await waitFor(() => expect(merge().getAttribute('aria-disabled')).toBeNull());
    fireEvent.click(merge());
    await waitFor(() => expect(merges(calls)).toHaveLength(1));
    expect(merges(calls)[0]).toEqual({
      resolutions: { [RATE.id]: 'branch' },
      ...SEEN,
      combineWords: null,
    });
  });

  it('names the combine-words setting its preview was worked out with', async () => {
    const calls = open({
      '/change-requests/5/merge-preview': { ...previewOf([RATE]), combineWords: true },
      '/change-requests/5/merge': { ...crFixture.main, id: 52, number: 4 },
    });
    fireEvent.click(await screen.findByTestId('option-branch'));
    await waitFor(() => expect(merge().getAttribute('aria-disabled')).toBeNull());
    fireEvent.click(merge());
    await waitFor(() => expect(merges(calls)).toHaveLength(1));
    expect(merges(calls)[0]).toMatchObject({ combineWords: true });
  });

  it('refused: compares again at once, drops the decision whose sides changed, names it and lands on it', async () => {
    const CHANGED = { ...RATE, main: { exists: true, text: '6.40%' } };
    const calls = mainMovesOnFirstMerge([RATE, OTHER], [CHANGED, OTHER]);
    const [first, second] = await screen.findAllByTestId('option-branch');
    fireEvent.click(first);
    fireEvent.click(second);
    await waitFor(() => expect(merge().getAttribute('aria-disabled')).toBeNull());
    merge().focus();
    fireEvent.click(merge());
    const again = await screen.findByTestId('decide-again');
    expect(again.textContent).toContain('1 conflict you had decided changed');
    expect(again.textContent).toContain('Name Cap');
    expect(screen.getByText(MOVED, { exact: false })).toBeTruthy();
    await waitFor(() => expect(document.activeElement).toBe(screen.getAllByTestId('conflict')[0]));
    // the other decision stands; the dropped one is made again, on the newer Main
    expect(merge().getAttribute('aria-disabled')).toBe('true');
    fireEvent.click(screen.getAllByTestId('option-branch')[0]);
    await waitFor(() => expect(merge().getAttribute('aria-disabled')).toBeNull());
    fireEvent.click(merge());
    await waitFor(() => expect(merges(calls)).toHaveLength(2));
    expect(merges(calls)[1]).toEqual({
      resolutions: { [RATE.id]: 'branch', [OTHER.id]: 'branch' },
      ...NEWER,
      combineWords: null,
    });
  });

  it('refused with no conflicts: compares again at once, says so and lands on it', async () => {
    const calls = mainMovesOnFirstMerge([], []);
    await waitFor(() => expect(merge().getAttribute('aria-disabled')).toBeNull());
    merge().focus();
    fireEvent.click(merge());
    const moved = await screen.findByTestId('main-moved');
    expect(moved.textContent).toContain(MOVED);
    await waitFor(() => expect(document.activeElement).toBe(moved));
    await waitFor(() => expect(merge().getAttribute('aria-disabled')).toBeNull());
    fireEvent.click(merge());
    await waitFor(() => expect(merges(calls)).toHaveLength(2));
    expect(merges(calls)[1]).toEqual({ resolutions: {}, ...NEWER, combineWords: null });
  });
});

describe('merging a request closed elsewhere', () => {
  it('loads the page again: it says the request is closed and offers no merge', async () => {
    let closed = false;
    open({
      '/change-requests/5': () => ({
        ...crFixture,
        access: OWNER,
        cr: { ...crFixture.cr, status: closed ? 'closed' : 'open' },
      }),
      '/change-requests/5/merge-preview': previewOf([RATE]),
      '/change-requests/5/merge': () => {
        closed = true;
        return failing(409, 'This change request is closed.', {
          code: 'conflict',
          reason: 'request_not_open',
        })();
      },
    });
    fireEvent.click(await screen.findByTestId('option-branch'));
    await waitFor(() => expect(merge().getAttribute('aria-disabled')).toBeNull());
    fireEvent.click(merge());
    expect(await screen.findByText(/This change request is closed/)).toBeTruthy();
    await waitFor(() => expect(screen.queryByTestId('complete-merge')).toBeNull());
  });
});

describe('merging after the draft moved (should 4)', () => {
  it('says the draft moved, not Main, and the banner goes once the person has decided again', async () => {
    const DRAFT_MOVED = 'A newer version of the draft was saved while you were deciding.';
    const CHANGED = { ...RATE, branch: { exists: true, text: '6.30%' } };
    const NEWER_DRAFT = { mainVersionId: 50, draftVersionId: 61 };
    let moved = false;
    open({
      '/change-requests/5/merge-preview': () =>
        moved ? previewOf([CHANGED], NEWER_DRAFT) : previewOf([RATE]),
      '/change-requests/5/merge': () => {
        moved = true;
        return failing(409, DRAFT_MOVED, { code: 'conflict', reason: 'head_moved' })();
      },
    });
    fireEvent.click(await screen.findByTestId('option-branch'));
    await waitFor(() => expect(merge().getAttribute('aria-disabled')).toBeNull());
    fireEvent.click(merge());
    const again = await screen.findByTestId('decide-again');
    expect(again.textContent).toContain('the draft got a newer version');
    expect(again.textContent).not.toContain('moved on');
    expect(screen.getByTestId('main-moved').textContent).toContain(DRAFT_MOVED);
    fireEvent.click(screen.getByTestId('option-branch'));
    await waitFor(() => expect(screen.queryByTestId('main-moved')).toBeNull());
    expect(screen.queryByTestId('decide-again')).toBeNull();
  });
});

describe('a merge refused by its self-check (should 5)', () => {
  const FAILED =
    'The merged file did not pass its self-check: Rent!B1 holds 1000 but should hold 1100, and 2 more. Merge in two steps.';

  it('stays beside the button after the toast would have gone, and holds the merge until something changes', async () => {
    open({
      '/change-requests/5/merge-preview': previewOf([RATE]),
      '/change-requests/5/merge': failing(409, FAILED, {
        code: 'conflict',
        reason: 'self_check_failed',
      }),
    });
    fireEvent.click(await screen.findByTestId('option-branch'));
    await waitFor(() => expect(merge().getAttribute('aria-disabled')).toBeNull());
    fireEvent.click(merge());
    const said = await screen.findByTestId('merge-refused-here');
    expect(said.textContent).toContain(FAILED);
    expect(said.closest('.toasts')).toBeNull();
    await waitFor(() => expect(merge().getAttribute('aria-disabled')).toBe('true'));
    // the same decisions would be refused the same way; another decision may not be
    fireEvent.click(screen.getByTestId('option-main'));
    await waitFor(() => expect(screen.queryByTestId('merge-refused-here')).toBeNull());
    await waitFor(() => expect(merge().getAttribute('aria-disabled')).toBeNull());
  });
});

describe('a merge from the request page refused by its self-check (should 5)', () => {
  it('stays in the merge box, beside the button, which is held while nothing has changed', async () => {
    const FAILED =
      'The merged file did not pass its self-check: Rent!B1 holds 1000. Merge in two steps.';
    const ready = {
      ...crFixture,
      access: OWNER,
      blockers: [],
      merge: { ...crFixture.merge, mainMoved: false, conflicts: 0 }, // merged from the box itself
    };
    fakeApi({
      '/instance': INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      '/change-requests/5': ready,
      '/change-requests/5/merge': failing(409, FAILED, {
        code: 'conflict',
        reason: 'self_check_failed',
      }),
    });
    render(
      <MemoryRouter initialEntries={['/cr/5']}>
        <App />
      </MemoryRouter>,
    );
    const button = (await screen.findByTestId('merge-button')) as HTMLButtonElement;
    // held either way: disabled for a blocker, busy while asking whether the last merge went through
    await waitFor(() => {
      expect(button.disabled).toBe(false);
      expect(button.getAttribute('aria-busy')).toBeNull();
    });
    fireEvent.click(button);
    const said = await screen.findByTestId('merge-refused-here');
    expect(said.textContent).toContain(FAILED);
    expect(said.closest('[data-testid="merge-box"]')).not.toBeNull();
    await waitFor(() =>
      expect((screen.getByTestId('merge-button') as HTMLButtonElement).disabled).toBe(true),
    );
  });
});

describe('merging after the merge rules or the files changed (changed_since_shown)', () => {
  const CHANGED_SINCE = 'This merge changed since it was shown to you.';

  it('compares again at once, says why, and drops the decision whose conflict is gone', async () => {
    let refused = false;
    const calls = open({
      '/change-requests/5/merge-preview': () =>
        // asked again, as the server answers: the setting changed, and Exit is no conflict now
        refused
          ? { ...previewOf([RATE]), combineWords: true, gone: [OTHER.id] }
          : previewOf([RATE, OTHER]),
      '/change-requests/5/merge': () => {
        if (refused) return { ...crFixture.main, id: 52, number: 4 };
        refused = true;
        return failing(409, CHANGED_SINCE, {
          code: 'conflict',
          reason: 'changed_since_shown',
          fields: [{ path: `resolutions.${OTHER.id}`, message: 'This conflict is gone.' }],
          fieldCount: 1,
        })();
      },
    });
    const [first, second] = await screen.findAllByTestId('option-branch');
    fireEvent.click(first);
    fireEvent.click(second);
    await waitFor(() => expect(merge().getAttribute('aria-disabled')).toBeNull());
    fireEvent.click(merge());
    const said = await screen.findByTestId('main-moved');
    await waitFor(() => expect(said.textContent).toContain('Compared again'));
    expect(said.textContent).toContain(CHANGED_SINCE);
    expect(screen.getByTestId('decisions-lapsed').textContent).toBe(
      '1 decision you made no longer applies because the merge rules or the files changed: its conflict is gone, so it was dropped.',
    );
    // merged on what is shown now: the decision that stands, and the setting it was worked out with
    await waitFor(() => expect(merge().getAttribute('aria-disabled')).toBeNull());
    fireEvent.click(merge());
    await waitFor(() => expect(merges(calls)).toHaveLength(2));
    expect(merges(calls)[1]).toEqual({
      resolutions: { [RATE.id]: 'branch' },
      ...SEEN,
      combineWords: true,
    });
  });
});

describe('the combine-words setting changed with the merge page open (fifteenth look, minor 8)', () => {
  it('says the setting changed, and why there are conflicts now', async () => {
    let turnedOff = false;
    open({
      '/change-requests/5/merge-preview': () =>
        turnedOff
          ? { ...previewOf([RATE, OTHER]), combineWords: false }
          : { ...previewOf([RATE]), combineWords: true },
    });
    await screen.findByTestId('option-branch');
    expect(screen.queryByTestId('combine-words-changed')).toBeNull();
    // the owner turned the setting off; the next preview the page asks for is worked out without it
    turnedOff = true;
    fireEvent.click(screen.getByTestId('option-branch'));
    const said = await screen.findByTestId('combine-words-changed');
    expect(said.textContent).toBe(
      'The workspace no longer combines edits to different sentences of one paragraph, so the merge was worked out again: such paragraphs are now conflicts to decide.',
    );
  });
});
