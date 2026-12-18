// @vitest-environment jsdom
/**
 * Minor 6 of the fourth look: an upload whose answer was lost, though it went through. The app
 * asks the server what became of its key, finds it done, and treats it as uploaded: the card
 * offers no upload on the old version, and nothing is sent again. Should the person's own version
 * still be named later (a refusal for it), it is said to be theirs, never someone else's.
 */
import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import type { ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { UploadCard } from '../../src/web/pages/draft/UploadCard';
import { ASK_AGAIN_MOST_MS } from '../../src/web/api/useAskAgain';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import draftFixture from './fixtures/drafts-5.json';
import { DRAFT_PAGE } from './fixtures/typed';
import { INSTANCE, PRIYA } from './instances';
import { App } from '../../src/web/App';
import { freshTab, STORAGE_MODES } from './storage-modes';
import { untilHolds } from './page-clock';

const KEY = 'attempt-0001-of-the-test';
const DRAFT_ID = DRAFT_PAGE.draft.id;
const UPLOAD = `/drafts/${DRAFT_ID}/versions`;
const MINE = { ...DRAFT_PAGE.head, id: 99, number: DRAFT_PAGE.head.number + 1, authorId: 'priya' };

beforeEach(() => {
  vi.spyOn(crypto, 'randomUUID').mockReturnValue(KEY);
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

function Card({ onDone }: { onDone: () => void }): ReactElement {
  return (
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <KnownPeople users={bootstrap.users}>
            <UploadCard
              draftId={DRAFT_ID}
              headVersionId={DRAFT_PAGE.head.id}
              kind="xlsx"
              fileName="Model.xlsx"
              onDone={onDone}
            />
          </KnownPeople>
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>
  );
}

function upload(): void {
  fireEvent.change(screen.getByTestId('upload-input'), {
    target: { files: [new File(['x'], 'Model.xlsx')] },
  });
  fireEvent.click(screen.getByTestId('upload-submit'));
}

const uploads = (calls: FakeCall[]): FakeCall[] => calls.filter((c) => c.path === UPLOAD);

/** every test here, with the browser's storage working, full, and throwing on any access */
describe.each(STORAGE_MODES)('with storage %s', (mode) => {
  beforeEach(() => freshTab(mode));

  describe('an upload whose answer was lost', () => {
    it('went through: is taken as uploaded, offers nothing on the old version, and is not sent again', async () => {
      vi.useFakeTimers();
      const api = fakeApi({
        [UPLOAD]: () => {
          throw new TypeError('Failed to fetch');
        },
        [`/idempotency/${KEY}`]: {
          state: 'done',
          status: 201,
          body: { ...MINE, notices: [] },
          canOpen: true,
        },
      });
      const done = vi.fn();
      render(<Card onDone={done} />);
      upload();
      await act(async () => {
        await vi.advanceTimersByTimeAsync(2 * ASK_AGAIN_MOST_MS);
      });
      // on the faked clock: waited for with the machine given its turns, not with waitFor
      await untilHolds(() => expect(done).toHaveBeenCalled());
      // as after its own answer: no refusal, no newer version named, the file gone from the card
      expect(screen.queryByText('Model.xlsx')).toBeNull();
      expect(screen.queryByTestId('upload-newer')).toBeNull();
      expect(screen.queryByTestId('upload-refused')).toBeNull();
      expect(uploads(api.calls)).toHaveLength(1);
    });

    it('a refusal naming the person’s own newer version says it is theirs', async () => {
      fakeApi({
        [`/drafts/${DRAFT_ID}`]: { ...DRAFT_PAGE, head: MINE },
        [UPLOAD]: failing(409, 'A newer version of the draft was saved.', {
          code: 'conflict',
          reason: 'head_moved',
          head: MINE,
        }),
      });
      render(<Card onDone={() => undefined} />);
      upload();
      const said = await screen.findByTestId('upload-newer');
      expect(said.textContent).toContain(`You added version ${MINE.number}`);
      expect(said.textContent).not.toContain('their changes');
    });
  });

  describe('a newer version by someone not among the page’s people', () => {
    it('is named from the draft as read again, not as an unknown person', async () => {
      const NOMI = {
        id: 'nomi',
        name: 'Nomi Okafor',
        title: 'Analyst',
        team: 'Finance',
        initials: 'NO',
        color: '#447',
      };
      const THEIRS = { ...MINE, authorId: NOMI.id };
      fakeApi({
        [`/drafts/${DRAFT_ID}`]: {
          ...DRAFT_PAGE,
          head: THEIRS,
          users: { ...DRAFT_PAGE.users, [NOMI.id]: NOMI },
        },
        [UPLOAD]: failing(409, 'A newer version of the draft was saved.', {
          code: 'conflict',
          reason: 'head_moved',
        }),
      });
      render(<Card onDone={() => undefined} />);
      upload();
      const said = await screen.findByTestId('upload-newer');
      expect(said.textContent).toContain('Nomi Okafor');
    });
  });

  describe('an upload to a draft closed meanwhile', () => {
    it('the draft page says the server’s words once the card is gone, not in a toast', async () => {
      const WORDS = 'This draft has already been merged or closed.';
      let closed = false;
      const OWNER = {
        role: 'owner',
        actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
        refusals: {},
      };
      fakeApi({
        '/instance': INSTANCE,
        '/me': PRIYA,
        '/bootstrap': bootstrap,
        [`/drafts/${draftFixture.draft.id}`]: () => ({
          ...draftFixture,
          access: OWNER,
          draft: { ...draftFixture.draft, status: closed ? 'closed' : 'active' },
        }),
        [`/drafts/${draftFixture.draft.id}/versions`]: () => {
          closed = true;
          return failing(409, WORDS, { code: 'conflict', reason: 'draft_not_active' })();
        },
      });
      render(
        <MemoryRouter initialEntries={[`/d/${draftFixture.draft.id}`]}>
          <App />
        </MemoryRouter>,
      );
      fireEvent.change(await screen.findByTestId('upload-input'), {
        target: { files: [new File(['x'], 'Lease.docx')] },
      });
      fireEvent.click(screen.getByTestId('upload-submit'));
      const said = await screen.findByTestId('draft-not-active');
      await waitFor(() => expect(said.textContent).toContain(WORDS));
      expect(said.textContent).toContain('Your file was not uploaded.');
      expect(screen.queryByTestId('upload-submit')).toBeNull();
    });
  });
});
