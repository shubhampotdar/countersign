// @vitest-environment jsdom
/**
 * Every page that sends a change, refused with each 409 the contract has: the server's words are
 * shown, a way on is offered, and no button is left that would only send the same thing again.
 * Each is started from a focused control, as a keyboard user would, and afterwards focus is on
 * something live: never the page itself, a control that went, or one that is disabled.
 */
import { act, fireEvent, render, screen } from '@testing-library/react';
import type { ReactElement } from 'react';
import { MemoryRouter, Route, Routes, useLocation } from 'react-router-dom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { ChangeRequestPageData, MergePreview } from '../../src/shared/api/change-requests';
import { ConflictReason } from '../../src/shared/api/common';
import { editDocumentDraft } from '../../src/shared/api/drafts';
import type { DraftRecord, FileRecord } from '../../src/shared/api/records';
import { call } from '../../src/web/api/call';
import { useAction } from '../../src/web/api/hooks';
import { NewComment } from '../../src/web/components/Comments';
import { MentionScope } from '../../src/web/components/mentions/MentionScope';
import { PlaceCopyModal } from '../../src/web/components/PlaceCopy';
import { ReviewModal } from '../../src/web/pages/change-request/ReviewModal';
import { MergeBox } from '../../src/web/pages/change-request/merge-box/MergeBox';
import { OpenMergeBox } from '../../src/web/pages/change-request/merge-box/OpenMergeBox';
import { AskReviewModal } from '../../src/web/pages/draft/AskReviewModal';
import { UploadCard } from '../../src/web/pages/draft/UploadCard';
import { DraftMoved, useDraftHead } from '../../src/web/pages/editor/DraftMoved';
import { CrumbsProvider } from '../../src/web/crumbs';
import { MergePage } from '../../src/web/pages/merge/MergePage';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { endpointFor } from './contract';
import { failing, fakeApi } from './fake-api';
import { forDecisions } from './merge-preview-answer';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import { browserLikeFocus } from './focus';
import { DRAFT_PAGE } from './fixtures/typed';
import { PLACED } from './placed';
import { until, untilHolds } from './page-clock';

/**
 * Every page here is driven on a faked clock: what a page draws is waited for with the machine
 * given its turns (a lazily loaded page is real work), never with findBy, which moves the faked
 * clock instead and can give up before the page has come.
 */
async function seen(testId: string): Promise<HTMLElement> {
  await until(() => screen.queryByTestId(testId) !== null);
  return screen.getByTestId(testId);
}

const OWNER = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const DRAFT_ID = DRAFT_PAGE.draft.id;
const wordsFor = (reason: ConflictReason): string => `Refused for ${reason}.`;

browserLikeFocus();

/** As a keyboard user does it: the control has focus when it is used. */
function press(control: HTMLElement): void {
  control.focus();
  fireEvent.click(control);
}

const NO_CONFLICTS: MergePreview = forDecisions(
  {
    mainVersionId: 50,
    draftVersionId: 60,
    mainMoved: false,
    combineWords: null,
    checkingMergedFile: false,
    conflicts: [],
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
  },
  {},
);

/** refusals the merge page answers by comparing again, saying what changed */
const COMPARED_AGAIN: ReadonlySet<ConflictReason> = new Set([
  'head_moved',
  'main_moved',
  'unresolved_conflicts',
  'changed_since_shown',
]);
/** A refusal that says the request or its draft is no longer open: the page, loaded again, shows it closed. */
const closes = (reason: ConflictReason): boolean =>
  reason === 'request_not_open' || reason === 'draft_not_active';

/** Where the page went, for a refusal whose way on is another page. */
function Address(): ReactElement {
  return <output data-testid="address">{useLocation().pathname}</output>;
}

function shell(element: ReactElement, at = '/'): ReactElement {
  return (
    <MemoryRouter initialEntries={[at]}>
      <Address />
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <KnownPeople users={bootstrap.users}>{element}</KnownPeople>
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>
  );
}

/** An editor's save, as the editors make it, with their save button's rule. */
/** A newer version that changed nothing the edits touch: they go on it at once. */
/** Putting the edits on a newer version is not what these tests are about: never saved. */
const NOT_PUT_ON = {
  editedOn: DRAFT_PAGE.head,
  edits: () => ({ edits: [], blocks: [] }),
  save: () => Promise.resolve(false),
};

function Editing(): ReactElement {
  const head = useDraftHead(DRAFT_PAGE, DRAFT_PAGE.head.id);
  const { run } = useAction();
  const save = (): void =>
    void run(async () => {
      await call(editDocumentDraft, {
        params: { id: DRAFT_ID },
        body: { blocks: [], message: 'm', headVersionId: head.headVersionId },
      });
    }, head.moved);
  return (
    <>
      <button type="button" disabled={head.stopped !== null} onClick={save}>
        Save
      </button>
      <DraftMoved
        draftId={DRAFT_ID}
        head={head}
        me="priya"
        outcome={{ state: 'none' }}
        onCheckAgain={() => undefined}
        putOn={NOT_PUT_ON}
      />
    </>
  );
}

interface Page {
  name: string;
  /** the request refused */
  path: string;
  /** answers the page needs besides the refused one; some depend on why it was refused */
  answers?: Record<string, unknown> | ((reason: ConflictReason) => Record<string, unknown>);
  /** where the page is, for one drawn by the router */
  at?: string;
  draw: (spy: () => void) => ReactElement;
  act: () => Promise<void>;
  /** what must hold once refused for `reason`: the way on, and no stale button */
  after: (reason: ConflictReason, spy: ReturnType<typeof vi.fn>) => Promise<void>;
  /**
   * where the refusal stays once a toast would have gone (a test id), beside the action or where
   * the way on is; null only when the way on is another page, which the refusal led to
   */
  stays: (reason: ConflictReason) => string | null;
  /**
   * refusals the page says in its own words, where it stays, rather than the server's: a newer
   * version named, with who added it and what to do, where the server's general advice (make the
   * change again) would contradict the editor's (put your edits on it)
   */
  ownWords?: (reason: ConflictReason) => boolean;
}

/** Not pressable: gone, disabled, or held (aria-disabled, still focusable, saying why when pressed). */
const disabled = (element: HTMLElement | null): boolean =>
  element === null ||
  (element as HTMLButtonElement).disabled ||
  element.getAttribute('aria-disabled') === 'true';

const PAGES: Page[] = [
  {
    name: 'an upload',
    stays: (reason) => (reason === 'head_moved' ? 'upload-newer' : 'upload-refused'),
    ownWords: (reason) => reason === 'head_moved',
    path: `/drafts/${DRAFT_ID}/versions`,
    answers: { [`/drafts/${DRAFT_ID}`]: { ...DRAFT_PAGE, head: { ...DRAFT_PAGE.head, id: 99 } } },
    draw: (spy) => (
      <UploadCard
        draftId={DRAFT_ID}
        headVersionId={DRAFT_PAGE.head.id}
        kind="xlsx"
        fileName="Model.xlsx"
        onDone={spy}
      />
    ),
    act: async () => {
      fireEvent.change(screen.getByTestId('upload-input'), {
        target: { files: [new File(['x'], 'Model.xlsx')] },
      });
      press(screen.getByTestId('upload-submit'));
    },
    after: async (reason, spy) => {
      if (reason === 'head_moved') await seen('upload-newer');
      await untilHolds(() => expect(spy).toHaveBeenCalled());
      expect(disabled(screen.getByTestId('upload-submit'))).toBe(true);
    },
  },
  {
    name: 'a review',
    stays: () => 'dialog-failure',
    path: '/change-requests/5/reviews',
    draw: (spy) => (
      <ReviewModal crId={5} versionId={41} initial="approved" onClose={spy} onDone={spy} />
    ),
    act: async () => {
      press(screen.getByTestId('submit-review'));
    },
    after: async () => {
      await seen('review-reload');
      expect(screen.queryByTestId('submit-review')).toBeNull();
    },
  },
  {
    name: 'an editor’s save',
    stays: (reason) => (reason === 'head_moved' ? 'draft-moved' : 'editor-stopped'),
    ownWords: (reason) => reason === 'head_moved',
    path: `/drafts/${DRAFT_ID}/doc-edits`,
    answers: { [`/drafts/${DRAFT_ID}`]: { ...DRAFT_PAGE, head: { ...DRAFT_PAGE.head, id: 99 } } },
    draw: () => <Editing />,
    act: async () => {
      press(screen.getByText('Save'));
    },
    after: async (reason) => {
      // a newer version is named, and saving again is still on the version edited; otherwise the
      // editor stops, with the way back to the draft
      if (reason === 'head_moved') await seen('draft-moved');
      else {
        await seen('editor-stopped');
        expect(disabled(screen.getByText('Save'))).toBe(true);
      }
    },
  },
  {
    name: 'a merge from the change request',
    stays: (reason) => (reason === 'unresolved_conflicts' ? null : 'merge-refused-here'),
    path: '/change-requests/5/merge',
    draw: (spy) => (
      <OpenMergeBox
        data={
          {
            ...crFixture,
            merge: { ...crFixture.merge, mainMoved: false, conflicts: 0 }, // merged from the box itself
            blockers: [],
            access: OWNER,
          } as unknown as ChangeRequestPageData
        }
        reload={spy}
      />
    ),
    act: async () => {
      press(screen.getByTestId('merge-button'));
    },
    after: async (reason, spy) => {
      // conflicts are decided on the merge page; otherwise, loaded again, the page shows the request as it is now
      if (reason === 'unresolved_conflicts')
        await untilHolds(() =>
          expect(screen.getByTestId('address').textContent).toBe('/cr/5/merge'),
        );
      else await untilHolds(() => expect(spy).toHaveBeenCalled());
    },
  },
  {
    name: 'closing the change request',
    stays: () => 'close-refused-here',
    path: '/change-requests/5/close',
    draw: (spy) => (
      <OpenMergeBox
        data={
          {
            ...crFixture,
            merge: { ...crFixture.merge, mainMoved: false, conflicts: 0 }, // merged from the box itself
            blockers: [],
            access: OWNER,
          } as unknown as ChangeRequestPageData
        }
        reload={spy}
      />
    ),
    act: async () => {
      press(screen.getByRole('button', { name: /Close request/ }));
    },
    after: async (_reason, spy) => {
      await untilHolds(() => expect(spy).toHaveBeenCalled());
    },
  },
  {
    name: 'asking for review',
    stays: () => 'ask-review-refused-here',
    path: `/drafts/28/change-request`,
    answers: { '/workspaces/3/members': { items: [], nextCursor: null } },
    draw: (spy) => (
      <AskReviewModal
        draft={{ ...DRAFT, id: 28 }}
        file={FILE}
        onClose={() => undefined}
        onStale={spy}
      />
    ),
    act: async () => {
      fireEvent.change(screen.getByTestId('cr-title'), { target: { value: 'A change' } });
      press(screen.getByTestId('open-cr'));
    },
    after: async (_reason, spy) => {
      // closed, and the draft page loaded again: it shows the request that is open, or the draft as it is
      await untilHolds(() => expect(spy).toHaveBeenCalled());
    },
  },
  {
    name: 'opening a returned copy as a draft',
    stays: () => 'dialog-failure',
    path: '/files/2/place/draft',
    answers: { '/files/2/place': PLACED },
    draw: (spy) => (
      <PlaceCopyModal
        fileId={2}
        kind="xlsx"
        userId="priya"
        mayChangeOthersDrafts={false}
        onClose={spy}
      />
    ),
    act: async () => {
      const input = document.querySelector('input[type="file"]');
      if (!input) throw new Error('no file input');
      fireEvent.change(input, { target: { files: [new File(['x'], 'Model.xlsx')] } });
      press(await seen('place-open'));
    },
    after: async () => {
      // back to choosing the copy: what was read is not opened as it was
      await untilHolds(() => expect(screen.queryByTestId('place-open')).toBeNull());
    },
  },
  {
    name: 'a comment',
    stays: () => 'comment-refused-here',
    path: '/change-requests/5/comments',
    draw: (spy) => (
      <MentionScope workspaceId={1}>
        <NewComment crId={5} anchor={null} onChanged={spy} />
      </MentionScope>
    ),
    act: async () => {
      fireEvent.change(screen.getByTestId('new-comment'), {
        target: { value: 'A note', selectionStart: 6 },
      });
      press(screen.getByTestId('post-comment'));
    },
    after: async (_reason, spy) => {
      // loaded again, a request that is not open shows no comment box
      await untilHolds(() => expect(spy).toHaveBeenCalled());
    },
  },
  {
    name: 'the merge page',
    stays: (reason) => {
      if (closes(reason)) return 'request-not-open';
      return COMPARED_AGAIN.has(reason) ? 'main-moved' : 'merge-refused-here';
    },
    // a request found closed replaces the page with its own words and the way back: the server's
    // were only on screen for the moment the page took to read the request again
    ownWords: closes,
    path: '/change-requests/5/merge',
    at: '/cr/5/merge',
    // the request reads as closed only once the merge was refused for it: a page that reads it
    // again before then (as it does while time passes) still finds it open
    answers: (reason) => ({
      '/change-requests/5': () => ({
        ...crFixture,
        access: OWNER,
        blockers: [],
        cr: { ...crFixture.cr, status: refusedYet && closes(reason) ? 'closed' : 'open' },
      }),
      '/change-requests/5/merge-preview': NO_CONFLICTS,
    }),
    draw: () => (
      <Routes>
        <Route
          path="/cr/:id/merge"
          element={
            <CrumbsProvider>
              <MergePage />
            </CrumbsProvider>
          }
        />
      </Routes>
    ),
    act: async () => {
      const button = await seen('complete-merge');
      await untilHolds(() => expect(button.getAttribute('aria-disabled')).toBeNull());
      press(button);
    },
    after: async () => undefined,
  },
  {
    name: 'reopening the change request',
    stays: () => 'reopen-refused-here',
    path: '/change-requests/5/reopen',
    draw: (spy) => (
      <MergeBox
        data={
          {
            ...crFixture,
            cr: { ...crFixture.cr, status: 'closed' },
            access: OWNER,
          } as unknown as ChangeRequestPageData
        }
        reload={spy}
      />
    ),
    act: async () => {
      press(screen.getByRole('button', { name: /Reopen/ }));
    },
    after: async (_reason, spy) => {
      await untilHolds(() => expect(spy).toHaveBeenCalled());
    },
  },
];

const AT = '2026-12-01T09:00:00.000Z';
const FILE: FileRecord = {
  id: 7,
  workspaceId: 3,
  name: 'SampleDoc.docx',
  kind: 'docx',
  createdBy: 'priya',
  createdAt: AT,
  mainVersionId: 43,
};
const DRAFT: DraftRecord = {
  id: 28,
  fileId: 7,
  name: 'A change',
  createdBy: 'priya',
  createdAt: AT,
  baseVersionId: 43,
  headVersionId: 44,
  status: 'active',
};

/**
 * A request that carries an idempotency key is asked again, not refused, while the first is still
 * running (`in_progress`): that is in idempotency.test.tsx. Every other request is refused.
 */
const askedAgain = (page: Page): boolean => endpointFor('POST', page.path)?.idempotent === true;

/** longer than any toast stays up */
const TOAST_GONE_MS = 8000;

/** Whether the request this case sends has been refused yet: set by its answer, per case. */
let refusedYet = false;

const CASES = PAGES.flatMap((page) =>
  ConflictReason.options
    .filter((reason) => reason !== 'in_progress' || !askedAgain(page))
    .map((reason) => ({ page, reason, label: `${page.name}: ${reason}` })),
);

describe('refused with a 409', () => {
  // a clock that runs, and can be moved on past the time a toast stays up
  beforeEach(() => {
    vi.useFakeTimers();
  });
  afterEach(() => {
    vi.useRealTimers();
  });
  it.each(CASES)('$label', async ({ page, reason }) => {
    refusedYet = false;
    const refusal = failing(409, wordsFor(reason), { code: 'conflict', reason });
    fakeApi({
      '/bootstrap': bootstrap,
      ...(typeof page.answers === 'function' ? page.answers(reason) : page.answers),
      [page.path]: () => {
        refusedYet = true;
        return refusal();
      },
    });
    const spy = vi.fn();
    render(shell(page.draw(spy), page.at));
    await page.act();
    const own = page.ownWords?.(reason) === true ? page.stays(reason) : null;
    if (own === null)
      await untilHolds(() =>
        expect(screen.getByText(wordsFor(reason), { exact: false })).toBeTruthy(),
      );
    else expect(await seen(own)).toBeTruthy();
    await page.after(reason, spy);
    // guard T: focus is on something live
    await untilHolds(() => {
      const focused = document.activeElement;
      expect(focused, 'focus fell to <body>').not.toBe(document.body);
      expect(focused?.isConnected, 'focus is on a control that went').toBe(true);
      expect(focused?.matches(':disabled'), 'focus is on a disabled control').toBe(false);
    });
    // the refusal stays on the page once any toast has gone, not only in that toast
    await act(() => vi.advanceTimersByTimeAsync(TOAST_GONE_MS));
    const where = page.stays(reason);
    if (where !== null) {
      const stayed = screen.queryByTestId(where);
      expect(stayed, `not said at ${where}`).not.toBeNull();
      expect(stayed?.closest('.toasts'), 'said only in a toast').toBeNull();
    }
  });
});

/**
 * A main action refused for its size (413 `too_large`: a merge over the engine's budget, an
 * upload over the limit) is refused before any work, with words saying what to do instead. Like a
 * 409, it stays beside the action after any toast has gone, and the action is held: sending the
 * same again would be refused the same way.
 */
const TOO_LARGE = 'This merge is too large to do at once. Merge the sheets in two change requests.';
const SIZED: { page: Page; stays: string; held: () => HTMLElement | null }[] = [
  {
    page: PAGES.find((p) => p.name === 'a merge from the change request') as Page,
    stays: 'merge-refused-here',
    held: () => screen.queryByTestId('merge-button'),
  },
  {
    page: PAGES.find((p) => p.name === 'the merge page') as Page,
    stays: 'merge-refused-here',
    held: () => screen.queryByTestId('complete-merge'),
  },
  {
    page: PAGES.find((p) => p.name === 'an upload') as Page,
    stays: 'upload-refused',
    held: () => screen.queryByTestId('upload-submit'),
  },
];

describe('refused as too large (413)', () => {
  beforeEach(() => {
    vi.useFakeTimers();
  });
  afterEach(() => {
    vi.useRealTimers();
  });

  it.each(SIZED.map((s) => ({ ...s, label: s.page.name })))(
    '$label',
    async ({ page, stays, held }) => {
      fakeApi({
        '/bootstrap': bootstrap,
        ...(typeof page.answers === 'function' ? page.answers('other') : page.answers),
        [page.path]: failing(413, TOO_LARGE, { code: 'too_large' }),
      });
      render(shell(page.draw(vi.fn()), page.at));
      await page.act();
      await seen(stays);
      await act(() => vi.advanceTimersByTimeAsync(TOAST_GONE_MS));
      const stayed = screen.getByTestId(stays);
      expect(stayed.textContent).toContain(TOO_LARGE);
      expect(stayed.closest('.toasts')).toBeNull();
      expect(disabled(held())).toBe(true);
    },
  );
});
