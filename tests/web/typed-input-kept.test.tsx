// @vitest-environment jsdom
/**
 * Guard R: what a person typed is theirs until they send it or throw it away. For every input
 * that is sent, and every way the sending can fail (each 409 reason, typed input not read, 401, 403, 429, 500, a time
 * limit, a dropped connection), afterwards: the text is still there, it is still there when the
 * page is drawn again from scratch (a reload), tied to the thing it was typed about, and focus is
 * on something a person can use, never `<body>` or a disabled control.
 */
import { act, fireEvent, render, screen } from '@testing-library/react';
import type { ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { ConflictReason } from '../../src/shared/api/common';
import type { DraftRecord, FileRecord } from '../../src/shared/api/records';
import { App } from '../../src/web/App';
import { LONG_TIME_LIMIT_MS } from '../../src/web/api/client';
import { NewComment } from '../../src/web/components/Comments';
import { MentionScope } from '../../src/web/components/mentions/MentionScope';
import { ReviewModal } from '../../src/web/pages/change-request/ReviewModal';
import { AskReviewModal } from '../../src/web/pages/draft/AskReviewModal';
import { SessionProvider } from '../../src/web/session';
import { keepFor } from '../../src/web/kept';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, notYet, type FakeAnswer } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import draft from './fixtures/drafts-5.json';
import { browserLikeFocus } from './focus';
import { INSTANCE, PRIYA } from './instances';
import { freshTab } from './storage-modes';

browserLikeFocus();
// what is typed is kept for the person signed in: Priya, as the App would set it
beforeEach(() => {
  freshTab();
  keepFor('priya');
});
afterEach(() => vi.useRealTimers());

const realSetTimeout = globalThis.setTimeout;
const realWait = (ms: number): Promise<void> =>
  new Promise((resolve) => {
    realSetTimeout(resolve, ms);
  });

/** Waits, in real time (lazy pages load in it), until `seen`. */
async function until(seen: () => boolean): Promise<void> {
  for (let step = 0; step < 300 && !seen(); step += 1) {
    await act(async () => {
      await realWait(10);
    });
  }
}

const dropped = (): never => {
  throw new TypeError('Failed to fetch');
};

/** Every way sending can fail, as the server (or the network) answers. */
const FAILURES: { name: string; answer: FakeAnswer }[] = [
  ...ConflictReason.options.map((reason) => ({
    name: `409 ${reason}`,
    answer: failing(409, 'Refused: something changed.', { code: 'conflict', reason }),
  })),
  // typed input the engine will not read (a date it will not guess): its words end with what to
  // type, and what was typed stays to correct (beside the cell in the editor: typed-refusal.test)
  {
    name: '400 typed input not read',
    answer: failing(
      400,
      'Cannot set Inputs!B2: “3/4/2024” could be 2024-03-04 or 2024-04-03, and a date is not guessed: type it as 2024-03-04 or 2024-04-03.',
      { code: 'invalid_request' },
    ),
  },
  { name: '401', answer: failing(401, 'You were signed out.', { code: 'unauthenticated' }) },
  { name: '403', answer: failing(403, 'You may not do that here.', { code: 'forbidden' }) },
  { name: '429', answer: failing(429, 'Too many requests. Try again in a minute.') },
  { name: '500', answer: failing(500, 'Something went wrong on the server.') },
  { name: 'a time limit', answer: () => new Promise(() => notYet) },
  { name: 'a dropped connection', answer: dropped },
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
const MAY_EDIT = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};

interface Input {
  name: string;
  /** the request that sends it */
  path: string;
  answers?: Record<string, FakeAnswer>;
  draw: () => ReactElement;
  /** the box typed into, once it is on screen */
  box: () => HTMLTextAreaElement | HTMLInputElement | null;
  /** what to wait for before typing */
  ready?: () => boolean;
  type: (box: HTMLTextAreaElement | HTMLInputElement, text: string) => void;
  send: () => HTMLElement;
}

const byTestId = (id: string) => () =>
  screen.queryByTestId(id) as HTMLTextAreaElement | HTMLInputElement | null;
const change = (box: HTMLTextAreaElement | HTMLInputElement, text: string): void => {
  fireEvent.change(box, { target: { value: text } });
};

const shell = (child: ReactElement): ReactElement => (
  <MemoryRouter>
    <ToastProvider>{child}</ToastProvider>
  </MemoryRouter>
);

const INPUTS: Input[] = [
  {
    name: 'a comment on the change request',
    path: '/change-requests/5/comments',
    draw: () =>
      shell(
        <MentionScope workspaceId={1}>
          <NewComment crId={5} anchor={null} onChanged={() => undefined} />
        </MentionScope>,
      ),
    box: byTestId('new-comment'),
    type: change,
    send: () => screen.getByTestId('post-comment'),
  },
  {
    name: 'a comment on a cell',
    path: '/change-requests/5/comments',
    draw: () =>
      shell(
        <MentionScope workspaceId={1}>
          <NewComment
            crId={5}
            anchor={{ sheet: 'Rent', r: 1, c: 2, addr: 'B1' }}
            onChanged={() => undefined}
          />
        </MentionScope>,
      ),
    box: byTestId('new-comment'),
    type: change,
    send: () => screen.getByTestId('post-comment'),
  },
  {
    name: 'a review note',
    path: '/change-requests/5/reviews',
    draw: () =>
      shell(
        <ReviewModal
          crId={5}
          versionId={41}
          initial="changes_requested"
          onClose={() => undefined}
          onDone={() => undefined}
        />,
      ),
    box: () => screen.queryByRole('textbox') as HTMLTextAreaElement | null,
    type: change,
    send: () => screen.getByTestId('submit-review'),
  },
  {
    name: 'a request for review’s description',
    path: '/drafts/28/change-request',
    answers: { '/workspaces/3/members': { items: [], nextCursor: null } },
    draw: () =>
      shell(
        <SessionProvider userId="priya" account={null}>
          <AskReviewModal
            draft={DRAFT}
            file={FILE}
            onClose={() => undefined}
            onStale={() => undefined}
          />
        </SessionProvider>,
      ),
    box: byTestId('cr-description'),
    type: change,
    send: () => screen.getByTestId('open-cr'),
  },
  {
    name: 'an edit in the document editor',
    path: `/drafts/${draft.draft.id}/doc-edits`,
    answers: {
      '/instance': INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      [`/drafts/${draft.draft.id}`]: {
        ...draft,
        file: { ...draft.file, kind: 'docx' },
        access: MAY_EDIT,
      },
      [`/versions/${draft.head.id}/view`]: {
        kind: 'docx',
        version: draft.head,
        model: { blocks: [{ index: 0, kind: 'p', text: 'The rent is 100.' }] },
      },
    },
    draw: () => (
      <MemoryRouter initialEntries={[`/d/${draft.draft.id}/edit`]}>
        <ToastProvider>
          <App />
        </ToastProvider>
      </MemoryRouter>
    ),
    ready: () => paragraph() !== null || byTestId('para-editor')() !== null,
    box: byTestId('para-editor'),
    type: (box, text) => {
      change(box, text);
    },
    send: () => screen.getByTestId('save-doc-edits'),
  },
];

/** The document's paragraph: as it was, or with the edit kept from before. */
const paragraph = (): HTMLElement | null =>
  screen.queryByText('The rent is 100.') ?? screen.queryByText(/^Typed for/);

/** Opens the paragraph for editing, if the input is the document editor's. */
function openBox(input: Input): HTMLTextAreaElement | HTMLInputElement {
  const shown = input.box();
  if (shown) return shown;
  const text = paragraph();
  if (!text) throw new Error('no paragraph');
  fireEvent.click(text);
  const box = input.box();
  if (!box) throw new Error(`no box for ${input.name}`);
  return box;
}

const CASES = INPUTS.flatMap((input) =>
  FAILURES.map((failure) => ({ input, failure, label: `${input.name} × ${failure.name}` })),
);

describe('typed input after a failure', () => {
  it.each(CASES)('$label', async ({ input, failure }) => {
    const text = `Typed for ${input.name}`;
    fakeApi({ ...input.answers, [input.path]: failure.answer });
    const first = render(input.draw());
    await until(() => (input.ready ?? (() => input.box() !== null))());
    input.type(openBox(input), text);
    vi.useFakeTimers({ shouldAdvanceTime: true });
    const send = input.send();
    send.focus();
    fireEvent.click(send);
    // long enough for any time limit, and for asking again with a key until it gives up
    await act(async () => {
      await vi.advanceTimersByTimeAsync(2 * LONG_TIME_LIMIT_MS + 60_000);
    });
    vi.useRealTimers();
    await until(() => !(send as HTMLButtonElement).disabled || !send.isConnected);
    const now = input.box();
    if (now) expect(now.value).toBe(text);
    const focused = document.activeElement;
    expect(focused === document.body ? '<body>' : focused?.tagName).not.toBe('<body>');
    expect(focused?.isConnected).toBe(true);
    expect((focused as HTMLButtonElement | null)?.disabled ?? false).toBe(false);
    // drawn again from scratch, as a reload does: the text is there, for the same thing
    first.unmount();
    render(input.draw());
    await until(() => (input.ready ?? (() => input.box() !== null))());
    expect(openBox(input).value).toBe(text);
  });
});
