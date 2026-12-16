// @vitest-environment jsdom
/**
 * A review and a new draft version each name the version they were made on, so the server can
 * refuse one made on a page that is out of date (409) instead of applying it to something newer.
 */
import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { decisionsToken } from '../../src/shared/api/change-requests';
import { editDocumentDraft } from '../../src/shared/api/drafts';
import { call } from '../../src/web/api/call';
import { KnownPeople } from '../../src/web/people';
import { useAction } from '../../src/web/api/hooks';
import { DraftMoved, useDraftHead } from '../../src/web/pages/editor/DraftMoved';
import { describe, expect, it, vi } from 'vitest';
import { ReviewModal } from '../../src/web/pages/change-request/ReviewModal';
import { UploadCard } from '../../src/web/pages/draft/UploadCard';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import { CR_5, DRAFT_PAGE } from './fixtures/typed';

const sent = (calls: FakeCall[], path: string): unknown =>
  calls.find((c) => c.method === 'POST' && c.path === path)?.body;

describe('acting on the version shown', () => {
  it('a review names the draft version it looked at', async () => {
    const api = fakeApi({ '/change-requests/5/reviews': { ok: true } });
    render(
      <MemoryRouter>
        <ToastProvider>
          <ReviewModal
            crId={5}
            versionId={41}
            initial="approved"
            onClose={() => undefined}
            onDone={() => undefined}
          />
        </ToastProvider>
      </MemoryRouter>,
    );
    fireEvent.click(screen.getByTestId('submit-review'));
    await waitFor(() =>
      expect(sent(api.calls, '/change-requests/5/reviews')).toEqual({
        state: 'approved',
        body: '',
        versionId: 41,
      }),
    );
  });

  it('an upload names the draft version it was made on', async () => {
    const api = fakeApi({
      '/bootstrap': bootstrap,
      '/drafts/9/versions': CR_5.head,
    });
    render(
      <MemoryRouter>
        <ToastProvider>
          <SessionProvider userId="priya" account={null}>
            <UploadCard
              draftId={9}
              headVersionId={44}
              kind="xlsx"
              fileName="Model.xlsx"
              onDone={() => undefined}
            />
          </SessionProvider>
        </ToastProvider>
      </MemoryRouter>,
    );
    const input = screen.getByTestId('upload-input');
    fireEvent.change(input, { target: { files: [new File(['x'], 'Model.xlsx')] } });
    fireEvent.change(screen.getByTestId('upload-message'), { target: { value: 'New opex' } });
    fireEvent.click(screen.getByTestId('upload-submit'));
    await waitFor(() =>
      expect(sent(api.calls, '/drafts/9/versions')).toEqual({
        message: 'New opex',
        headVersionId: '44',
      }),
    );
  });
});

/** An editor's save, reduced to what a refused save needs. */
/** A newer version that changed nothing the edits touch: they go on it at once. */
/** Putting the edits on a newer version is not what these tests are about: never saved. */
const NOT_PUT_ON = {
  editedOn: DRAFT_PAGE.head,
  edits: () => ({ edits: [], blocks: [] }),
  save: () => Promise.resolve(false),
};

function Editing(): React.ReactElement {
  const head = useDraftHead(DRAFT_PAGE, DRAFT_PAGE.head.id);
  const { run } = useAction();
  const save = (): void =>
    void run(async () => {
      await call(editDocumentDraft, {
        params: { id: DRAFT_PAGE.draft.id },
        body: {
          blocks: [{ index: 0, text: 'New words' }],
          message: 'm',
          headVersionId: head.headVersionId,
        },
      });
    }, head.moved);
  return (
    <>
      <button type="button" onClick={save}>
        Save
      </button>
      <DraftMoved
        draftId={DRAFT_PAGE.draft.id}
        head={head}
        me="priya"
        outcome={{ state: 'none' }}
        onCheckAgain={() => undefined}
        putOn={NOT_PUT_ON}
      />
    </>
  );
}

describe('refused as out of date (409)', () => {
  it('a review shows the server’s reason and offers to load the page again', async () => {
    fakeApi({
      '/change-requests/5/reviews': failing(
        409,
        'There is a newer version of this draft. Look at it first.',
        { code: 'conflict', reason: 'head_moved' },
      ),
    });
    const onDone = vi.fn();
    render(
      <ToastProvider>
        <ReviewModal crId={5} versionId={41} initial="approved" onClose={vi.fn()} onDone={onDone} />
      </ToastProvider>,
    );
    fireEvent.click(screen.getByTestId('submit-review'));
    expect(
      await screen.findByText('There is a newer version of this draft. Look at it first.'),
    ).toBeTruthy();
    expect(screen.getByTestId('review-reload').textContent).toBe('Show the newer version');
    fireEvent.click(screen.getByTestId('review-reload'));
    expect(onDone).toHaveBeenCalled();
  });

  it('an upload refused for a newer version drops the chosen file and names that version', async () => {
    const newer = { ...DRAFT_PAGE.head, id: 77, number: 7, authorId: 'marcus' };
    fakeApi({
      '/bootstrap': bootstrap,
      [`/drafts/${DRAFT_PAGE.draft.id}`]: { ...DRAFT_PAGE, head: newer },
      [`/drafts/${DRAFT_PAGE.draft.id}/versions`]: failing(
        409,
        'Another version was added to this draft meanwhile.',
        { code: 'conflict', reason: 'head_moved' },
      ),
    });
    const onDone = vi.fn();
    render(
      <MemoryRouter>
        <ToastProvider>
          <SessionProvider userId="priya" account={null}>
            <KnownPeople users={bootstrap.users}>
              <UploadCard
                draftId={DRAFT_PAGE.draft.id}
                headVersionId={44}
                kind="xlsx"
                fileName="Model.xlsx"
                onDone={onDone}
              />
            </KnownPeople>
          </SessionProvider>
        </ToastProvider>
      </MemoryRouter>,
    );
    fireEvent.change(screen.getByTestId('upload-input'), {
      target: { files: [new File(['x'], 'Model.xlsx')] },
    });
    fireEvent.click(screen.getByTestId('upload-submit'));
    const moved = await screen.findByTestId('upload-newer');
    expect(moved.textContent).toContain('Version 7');
    expect(moved.textContent).toContain('Marcus Chen');
    // offered to download, through the client like any call (no plain link)
    expect(within(moved).getByRole('button', { name: /Download version 7/ })).toBeTruthy();
    // nothing chosen any more: one click cannot put the old copy on top of version 7
    expect(screen.queryByText('Model.xlsx')).toBeNull();
    expect((screen.getByTestId('upload-submit') as HTMLButtonElement).disabled).toBe(true);
    expect(onDone).toHaveBeenCalled();
  });

  it('an edit refused for a newer version goes on top of it only when the person says so, by a merge', async () => {
    const id = DRAFT_PAGE.draft.id;
    const newer = {
      ...DRAFT_PAGE.head,
      id: DRAFT_PAGE.head.id + 1,
      number: DRAFT_PAGE.head.number + 1,
    };
    let saves = 0;
    const api = fakeApi({
      [`/drafts/${id}`]: { ...DRAFT_PAGE, head: newer },
      [`/drafts/${id}/doc-edits`]: () => {
        saves += 1;
        return failing(409, 'The draft moved.', { code: 'conflict', reason: 'head_moved' })();
      },
      [`/drafts/${id}/rebase-preview`]: {
        editedOn: DRAFT_PAGE.head.id,
        onto: newer.id,
        decisions: decisionsToken({}),
        clean: true,
        conflicts: [],
        conflictsFrom: 0,
        conflictCount: 0,
        decided: 0,
        unresolved: 0,
        gone: [],
        goneCount: 0,
        notices: [],
      },
    });
    render(
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <KnownPeople users={bootstrap.users}>
            <Editing />
          </KnownPeople>
        </SessionProvider>
      </ToastProvider>,
    );
    fireEvent.click(screen.getByText('Save'));
    const moved = await screen.findByTestId('draft-moved');
    expect(moved.textContent).toContain(`version ${newer.number}`);
    // saving again is still against the version the edits were made on
    fireEvent.click(screen.getByText('Save'));
    await waitFor(() => expect(saves).toBe(2));
    fireEvent.click(
      within(screen.getByTestId('draft-moved')).getByRole('button', {
        name: `Put my edits on draft version ${newer.number}`,
      }),
    );
    // merged first, by the server, from the version the edits were made on: what clashes is shown
    await screen.findByTestId('put-on-newer-choice');
    const asked = api.calls.find((c) => c.path.endsWith('/rebase-preview'))?.body as {
      editedOn: number;
      onto: number;
    };
    expect([asked.editedOn, asked.onto]).toEqual([DRAFT_PAGE.head.id, newer.id]);
    // a plain save is still against the version the edits were made on, never quietly moved
    const sentHeads = api.calls
      .filter((c) => c.path.endsWith('/doc-edits'))
      .map((c) => (c.body as { headVersionId: number }).headVersionId);
    expect(sentHeads).toEqual([DRAFT_PAGE.head.id, DRAFT_PAGE.head.id]);
  });

  it('an edit to a draft that closed meanwhile shows the server’s reason, not a newer version', async () => {
    const id = DRAFT_PAGE.draft.id;
    fakeApi({
      // the draft's head differs too: the reason, not a comparison of heads, decides what is said
      [`/drafts/${id}`]: {
        ...DRAFT_PAGE,
        head: { ...DRAFT_PAGE.head, id: DRAFT_PAGE.head.id + 1 },
      },
      [`/drafts/${id}/doc-edits`]: failing(409, 'This draft was closed.', {
        code: 'conflict',
        reason: 'draft_not_active',
      }),
    });
    render(
      <MemoryRouter>
        <ToastProvider>
          <Editing />
        </ToastProvider>
      </MemoryRouter>,
    );
    fireEvent.click(screen.getByText('Save'));
    // the editor stops: saving again would only be refused, so the way back is offered instead
    const stopped = await screen.findByTestId('editor-stopped');
    expect(stopped.textContent).toContain('This draft was closed.');
    expect(
      within(stopped)
        .getByRole('link', { name: /Back to the draft/ })
        .getAttribute('href'),
    ).toBe(`/d/${id}`);
    expect(screen.queryByTestId('draft-moved')).toBeNull();
  });
});
