// @vitest-environment jsdom
/**
 * Every page that sends a change, refused with each 409 the contract has: the server's words are
 * shown, a way on is offered, and no button is left that would only send the same thing again.
 * Each is started from a focused control, as a keyboard user would, and afterwards focus is on
 * something live: never the page itself, a control that went, or one that is disabled.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import type { ReactElement } from 'react';
import { MemoryRouter, Route, Routes, useLocation } from 'react-router-dom';
import { describe, expect, it, vi } from 'vitest';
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
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import { browserLikeFocus } from './focus';
import { DRAFT_PAGE } from './fixtures/typed';
import { PLACED } from './placed';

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

const NO_CONFLICTS: MergePreview = {
  mainVersionId: 50,
  draftVersionId: 60,
  mainMoved: false,
  checkingMergedFile: false,
  conflicts: [],
  unresolved: 0,
  stats: {},
  impact: null,
  writer: null,
  interactions: null,
  blockers: [],
  approvals: 1,
  required: 1,
  rule: null,
  notices: [],
};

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
      <DraftMoved draftId={DRAFT_ID} head={head} />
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
}

const disabled = (element: HTMLElement | null): boolean =>
  element === null || (element as HTMLButtonElement).disabled;

const PAGES: Page[] = [
  {
    name: 'an upload',
    path: `/drafts/${DRAFT_ID}/versions`,
    answers: { [`/drafts/${DRAFT_ID}`]: { ...DRAFT_PAGE, head: { ...DRAFT_PAGE.head, id: 99 } } },
    draw: (spy) => (
      <UploadCard draftId={DRAFT_ID} headVersionId={DRAFT_PAGE.head.id} kind="xlsx" onDone={spy} />
    ),
    act: async () => {
      fireEvent.change(screen.getByTestId('upload-input'), {
        target: { files: [new File(['x'], 'Model.xlsx')] },
      });
      press(screen.getByTestId('upload-submit'));
    },
    after: async (reason, spy) => {
      if (reason === 'head_moved') await screen.findByTestId('upload-newer');
      await waitFor(() => expect(spy).toHaveBeenCalled());
      expect(disabled(screen.getByTestId('upload-submit'))).toBe(true);
    },
  },
  {
    name: 'a review',
    path: '/change-requests/5/reviews',
    draw: (spy) => (
      <ReviewModal crId={5} versionId={41} initial="approved" onClose={spy} onDone={spy} />
    ),
    act: async () => {
      press(screen.getByTestId('submit-review'));
    },
    after: async () => {
      await screen.findByTestId('review-reload');
      expect(screen.queryByTestId('submit-review')).toBeNull();
    },
  },
  {
    name: 'an editor’s save',
    path: `/drafts/${DRAFT_ID}/doc-edits`,
    answers: { [`/drafts/${DRAFT_ID}`]: { ...DRAFT_PAGE, head: { ...DRAFT_PAGE.head, id: 99 } } },
    draw: () => <Editing />,
    act: async () => {
      press(screen.getByText('Save'));
    },
    after: async (reason) => {
      // a newer version is named, and saving again is still on the version edited; otherwise the
      // editor stops, with the way back to the draft
      if (reason === 'head_moved') await screen.findByTestId('draft-moved');
      else {
        await screen.findByTestId('editor-stopped');
        expect(disabled(screen.getByText('Save'))).toBe(true);
      }
    },
  },
  {
    name: 'a merge from the change request',
    path: '/change-requests/5/merge',
    draw: (spy) => (
      <OpenMergeBox
        data={
          {
            ...crFixture,
            merge: { ...crFixture.merge, conflicts: 0 },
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
        await waitFor(() => expect(screen.getByTestId('address').textContent).toBe('/cr/5/merge'));
      else await waitFor(() => expect(spy).toHaveBeenCalled());
    },
  },
  {
    name: 'closing the change request',
    path: '/change-requests/5/close',
    draw: (spy) => (
      <OpenMergeBox
        data={
          {
            ...crFixture,
            merge: { ...crFixture.merge, conflicts: 0 },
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
      await waitFor(() => expect(spy).toHaveBeenCalled());
    },
  },
  {
    name: 'asking for review',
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
      await waitFor(() => expect(spy).toHaveBeenCalled());
    },
  },
  {
    name: 'opening a returned copy as a draft',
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
      press(await screen.findByTestId('place-open'));
    },
    after: async () => {
      // back to choosing the copy: what was read is not opened as it was
      await waitFor(() => expect(screen.queryByTestId('place-open')).toBeNull());
    },
  },
  {
    name: 'a comment',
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
      await waitFor(() => expect(spy).toHaveBeenCalled());
    },
  },
  {
    name: 'the merge page',
    path: '/change-requests/5/merge',
    at: '/cr/5/merge',
    answers: (reason) => {
      let refused = false;
      return {
        '/change-requests/5': () => ({
          ...crFixture,
          access: OWNER,
          blockers: [],
          cr: { ...crFixture.cr, status: refused && closes(reason) ? 'closed' : 'open' },
        }),
        '/change-requests/5/merge-preview': () => {
          refused = true;
          return NO_CONFLICTS;
        },
      };
    },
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
      const button = await screen.findByTestId('complete-merge');
      await waitFor(() => expect((button as HTMLButtonElement).disabled).toBe(false));
      press(button);
    },
    after: async () => undefined,
  },
  {
    name: 'reopening the change request',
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
      await waitFor(() => expect(spy).toHaveBeenCalled());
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

const CASES = PAGES.flatMap((page) =>
  ConflictReason.options
    .filter((reason) => reason !== 'in_progress' || !askedAgain(page))
    .map((reason) => ({ page, reason, label: `${page.name}: ${reason}` })),
);

describe('refused with a 409', () => {
  it.each(CASES)('$label', async ({ page, reason }) => {
    fakeApi({
      '/bootstrap': bootstrap,
      ...(typeof page.answers === 'function' ? page.answers(reason) : page.answers),
      [page.path]: failing(409, wordsFor(reason), { code: 'conflict', reason }),
    });
    const spy = vi.fn();
    render(shell(page.draw(spy), page.at));
    await page.act();
    expect(await screen.findByText(wordsFor(reason), { exact: false })).toBeTruthy();
    await page.after(reason, spy);
    // guard T: focus is on something live
    await waitFor(() => {
      const focused = document.activeElement;
      expect(focused, 'focus fell to <body>').not.toBe(document.body);
      expect(focused?.isConnected, 'focus is on a control that went').toBe(true);
      expect(focused?.matches(':disabled'), 'focus is on a disabled control').toBe(false);
    });
  });
});
