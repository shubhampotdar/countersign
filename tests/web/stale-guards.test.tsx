// @vitest-environment jsdom
/**
 * A review and a new draft version each name the version they were made on, so the server can
 * refuse one made on a page that is out of date (409) instead of applying it to something newer.
 */
import { fireEvent, render, screen, waitFor } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { editDocumentDraft } from '../../src/shared/api/drafts';
import { call } from '../../src/web/api/call';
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
            <UploadCard draftId={9} headVersionId={44} kind="xlsx" onDone={() => undefined} />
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
function Editing(): React.ReactElement {
  const head = useDraftHead(DRAFT_PAGE);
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
      <DraftMoved draftId={DRAFT_PAGE.draft.id} newer={head.newer} />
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

  it('an upload says why, loads the page again and keeps the chosen file', async () => {
    fakeApi({
      '/bootstrap': bootstrap,
      '/drafts/9/versions': failing(409, 'Someone added version 7 to this draft meanwhile.'),
    });
    const onDone = vi.fn();
    render(
      <MemoryRouter>
        <ToastProvider>
          <SessionProvider userId="priya" account={null}>
            <UploadCard draftId={9} headVersionId={44} kind="xlsx" onDone={onDone} />
          </SessionProvider>
        </ToastProvider>
      </MemoryRouter>,
    );
    fireEvent.change(screen.getByTestId('upload-input'), {
      target: { files: [new File(['x'], 'Model.xlsx')] },
    });
    fireEvent.change(screen.getByTestId('upload-message'), { target: { value: 'New opex' } });
    fireEvent.click(screen.getByTestId('upload-submit'));
    expect(
      await screen.findByText('Someone added version 7 to this draft meanwhile.'),
    ).toBeTruthy();
    expect(onDone).toHaveBeenCalled();
    expect(screen.getByText('Model.xlsx')).toBeTruthy();
  });

  it('an edit saved after someone else’s names their version and goes on top of it next time', async () => {
    const id = DRAFT_PAGE.draft.id;
    const newer = {
      ...DRAFT_PAGE.head,
      id: DRAFT_PAGE.head.id + 1,
      number: DRAFT_PAGE.head.number + 1,
    };
    let saves = 0;
    const api = fakeApi({
      [`/drafts/${id}`]: { ...DRAFT_PAGE, head: newer },
      [`/drafts/${id}/doc-edits`]: () =>
        ++saves === 1
          ? failing(409, 'The draft moved.', { code: 'conflict', reason: 'head_moved' })()
          : newer,
    });
    render(
      <ToastProvider>
        <Editing />
      </ToastProvider>,
    );
    fireEvent.click(screen.getByText('Save'));
    expect((await screen.findByTestId('draft-moved')).textContent).toContain(
      `version ${newer.number}`,
    );
    fireEvent.click(screen.getByText('Save'));
    await waitFor(() => expect(saves).toBe(2));
    const sentHeads = api.calls
      .filter((c) => c.path.endsWith('/doc-edits'))
      .map((c) => (c.body as { headVersionId: number }).headVersionId);
    expect(sentHeads).toEqual([DRAFT_PAGE.head.id, newer.id]);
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
      <ToastProvider>
        <Editing />
      </ToastProvider>,
    );
    fireEvent.click(screen.getByText('Save'));
    expect(await screen.findByText('This draft was closed.')).toBeTruthy();
    expect(screen.queryByTestId('draft-moved')).toBeNull();
  });
});
