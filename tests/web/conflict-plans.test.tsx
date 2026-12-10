// @vitest-environment jsdom
/**
 * Every page that sends a change, refused with each 409 the contract has: the server's words are
 * shown, a way on is offered, and no button is left that would only send the same thing again.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import type { ReactElement } from 'react';
import { MemoryRouter, useLocation } from 'react-router-dom';
import { describe, expect, it, vi } from 'vitest';
import type { ChangeRequestPageData } from '../../src/shared/api/change-requests';
import { ConflictReason } from '../../src/shared/api/common';
import { editDocumentDraft } from '../../src/shared/api/drafts';
import type { DraftRecord, FileRecord } from '../../src/shared/api/records';
import { call } from '../../src/web/api/call';
import { useAction } from '../../src/web/api/hooks';
import { NewComment } from '../../src/web/components/Comments';
import { MentionScope } from '../../src/web/components/mentions/MentionScope';
import { PlaceCopyModal } from '../../src/web/components/PlaceCopy';
import { ReviewModal } from '../../src/web/pages/change-request/ReviewModal';
import { OpenMergeBox } from '../../src/web/pages/change-request/merge-box/OpenMergeBox';
import { AskReviewModal } from '../../src/web/pages/draft/AskReviewModal';
import { UploadCard } from '../../src/web/pages/draft/UploadCard';
import { DraftMoved, useDraftHead } from '../../src/web/pages/editor/DraftMoved';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import { DRAFT_PAGE } from './fixtures/typed';
import { PLACED } from './placed';

const OWNER = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const DRAFT_ID = DRAFT_PAGE.draft.id;
const wordsFor = (reason: ConflictReason): string => `Refused for ${reason}.`;

/** Where the page went, for a refusal whose way on is another page. */
function Address(): ReactElement {
  return <output data-testid="address">{useLocation().pathname}</output>;
}

function shell(element: ReactElement): ReactElement {
  return (
    <MemoryRouter>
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
  const head = useDraftHead(DRAFT_PAGE);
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
  /** answers the page needs besides the refused one */
  answers?: Record<string, unknown>;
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
      fireEvent.click(screen.getByTestId('upload-submit'));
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
      fireEvent.click(screen.getByTestId('submit-review'));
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
      fireEvent.click(screen.getByText('Save'));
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
      fireEvent.click(screen.getByTestId('merge-button'));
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
      fireEvent.click(screen.getByRole('button', { name: /Close request/ }));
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
      fireEvent.click(screen.getByTestId('open-cr'));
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
      fireEvent.click(await screen.findByTestId('place-open'));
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
      fireEvent.click(screen.getByTestId('post-comment'));
    },
    after: async (_reason, spy) => {
      // loaded again, a request that is not open shows no comment box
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

const CASES = PAGES.flatMap((page) =>
  ConflictReason.options.map((reason) => ({ page, reason, label: `${page.name}: ${reason}` })),
);

describe('refused with a 409', () => {
  it.each(CASES)('$label', async ({ page, reason }) => {
    fakeApi({
      '/bootstrap': bootstrap,
      ...page.answers,
      [page.path]: failing(409, wordsFor(reason), { code: 'conflict', reason }),
    });
    const spy = vi.fn();
    render(shell(page.draw(spy)));
    await page.act();
    expect(await screen.findByText(wordsFor(reason), { exact: false })).toBeTruthy();
    await page.after(reason, spy);
  });
});
