// @vitest-environment jsdom
/**
 * Every keyed write of the contract, on the page that sends it: an answer that cannot tell, and a
 * server that cannot be asked about it, leave the page saying it cannot tell, with Check again.
 * Sending again uses the same key (the server gives its first outcome); Check again asks the
 * key's status; and the page ends showing what is so (done: what the write made; not made: that
 * it has not gone through so far, and sending again is safe). One key is ever sent for the one write. The editor's two saves are in
 * save-owns-its-edits.test.tsx.
 */
import { act, fireEvent, render, screen } from '@testing-library/react';
import type { ReactElement } from 'react';
import { MemoryRouter } from 'react-router-dom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { ChangeRequestPageData } from '../../src/shared/api/change-requests';
import { IDEMPOTENCY_HEADER } from '../../src/shared/api/common';
import { App } from '../../src/web/App';
import { keepFor } from '../../src/web/kept';
import { OpenMergeBox } from '../../src/web/pages/change-request/merge-box/OpenMergeBox';
import { UploadCard } from '../../src/web/pages/draft/UploadCard';
import { AddFileModal } from '../../src/web/pages/workspace/AddFileModal';
import { KnownPeople } from '../../src/web/people';
import { SessionProvider } from '../../src/web/session';
import { ToastProvider } from '../../src/web/toast';
import { answering, BAD_ANSWERS } from './bad-answers';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import filePage from './fixtures/files-1.json';
import { INSTANCE, PRIYA } from './instances';
import { PLACED } from './placed';
import { freshTab } from './storage-modes';

const OWNER = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const KEY = 'attempt-0001-of-the-test';
const FILE = filePage.file.id;

/** What the server knows of the key, as the test moves it along. */
type Status = 'unreachable' | 'done' | 'none';

interface Write {
  name: string;
  /** the path the write is sent to */
  path: string;
  /** the notice's test id */
  notice: string;
  /** what the server answers when the write was made */
  made: unknown;
  /** answers for everything else the page reads */
  reads: Record<string, unknown>;
  /** opens the page and gets as far as sending the write */
  open: (done: () => void) => Promise<void>;
  /** sends it (again) */
  send: () => void;
  /** made: the page shows what the write made */
  showsMade: () => boolean;
}

function inShell(element: ReactElement): void {
  render(
    <MemoryRouter>
      <ToastProvider>
        <SessionProvider userId="priya" account={null}>
          <KnownPeople users={bootstrap.users}>{element}</KnownPeople>
        </SessionProvider>
      </ToastProvider>
    </MemoryRouter>,
  );
}
const choose = (testId: string, name: string): void => {
  fireEvent.change(screen.getByTestId(testId), { target: { files: [new File(['x'], name)] } });
};
const said = (): string => document.body.textContent ?? '';
let doneCalls = 0;

const WRITES: Write[] = [
  {
    name: 'merge, from the request’s page',
    path: '/change-requests/5/merge',
    notice: 'merge-attempt',
    made: { ...crFixture.head, number: 4 },
    reads: {},
    open: async (done) => {
      const data = {
        ...crFixture,
        merge: { ...crFixture.merge, conflicts: 0 },
        blockers: [],
        access: OWNER,
      } as unknown as ChangeRequestPageData;
      inShell(<OpenMergeBox data={data} reload={done} />);
      await screen.findByTestId('merge-button');
    },
    send: () => fireEvent.click(screen.getByTestId('merge-button')),
    showsMade: () => doneCalls > 0 && said().includes('Merged into Main'),
  },
  {
    name: 'upload of a new version',
    path: '/drafts/9/versions',
    notice: 'upload-attempt',
    made: { ...crFixture.head, notices: [] },
    reads: {},
    open: async (done) => {
      inShell(
        <UploadCard
          draftId={9}
          headVersionId={44}
          kind="xlsx"
          fileName="Model.xlsx"
          onDone={done}
        />,
      );
      choose('upload-input', 'Model.xlsx');
      await screen.findByTestId('upload-submit');
    },
    send: () => fireEvent.click(screen.getByTestId('upload-submit')),
    showsMade: () => doneCalls > 0 && said().includes('New version added to the draft'),
  },
  {
    name: 'new file',
    path: '/workspaces/1/files',
    notice: 'add-file-attempt',
    made: { ...filePage.file, name: 'Lease.docx', notices: [] },
    reads: {},
    open: async (done) => {
      inShell(<AddFileModal workspaceId={1} onClose={() => undefined} onDone={done} />);
      choose('add-file-input', 'Lease.docx');
      await screen.findByTestId('add-file-submit');
    },
    send: () => fireEvent.click(screen.getByTestId('add-file-submit')),
    showsMade: () => doneCalls > 0 && said().includes('Lease.docx added to Main'),
  },
  {
    name: 'draft from a returned copy',
    path: `/files/${FILE}/place/draft`,
    notice: 'place-attempt',
    made: { draft: { id: 77, name: 'Returned copy' } },
    reads: {
      '/instance': INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      [`/files/${FILE}`]: filePage,
      [`/files/${FILE}/place`]: PLACED,
    },
    open: async () => {
      render(
        <MemoryRouter initialEntries={[`/f/${FILE}`]}>
          <ToastProvider>
            <App />
          </ToastProvider>
        </MemoryRouter>,
      );
      fireEvent.click(await screen.findByTestId('place-copy', undefined, { timeout: 5000 }));
      choose('place-input', 'Model - lender.xlsx');
      await screen.findByTestId('place-open', undefined, { timeout: 5000 });
    },
    send: () => fireEvent.click(screen.getByTestId('place-open')),
    showsMade: () => said().includes('Opened as a draft'),
  },
];

interface Server {
  status: Status;
  /** the keys each send of the write came with */
  keys: (string | null)[];
}

function serve(write: Write, bad: () => Promise<Response> | null): Server {
  const server: Server = { status: 'unreachable', keys: [] };
  vi.stubGlobal(
    'fetch',
    vi.fn((input: string, init?: RequestInit) => {
      const at = input.replace(/^\/api/, '');
      if (at === `/idempotency/${KEY}`) {
        if (server.status === 'unreachable')
          return Promise.reject(new TypeError('Failed to fetch'));
        return Promise.resolve(
          Response.json(
            server.status === 'done'
              ? { state: 'done', status: 201, body: write.made, canOpen: true }
              : { state: 'none' },
          ),
        );
      }
      if (at === write.path && init?.method === 'POST') {
        server.keys.push(new Headers(init.headers).get(IDEMPOTENCY_HEADER));
        return answering(bad, init);
      }
      if (at in write.reads) return Promise.resolve(Response.json(write.reads[at]));
      return Promise.resolve(
        Response.json({ error: 'Not found.', code: 'not_found', requestId: 'r' }, { status: 404 }),
      );
    }),
  );
  return server;
}

const realSetTimeout = globalThis.setTimeout;
async function until(seen: () => boolean): Promise<void> {
  for (let step = 0; step < 300 && !seen(); step += 1) {
    await act(async () => {
      await new Promise((resolve) => {
        realSetTimeout(resolve, 10);
      });
    });
  }
}
/** Long enough for the app to ask every time it will, and give up: a long write waits 10 minutes, then asks for twice that. */
async function giveUp(): Promise<void> {
  await act(async () => {
    await vi.advanceTimersByTimeAsync(45 * 60_000);
  });
}

/** Time passes in small steps until `seen`, for at most as long as `giveUp`. */
async function passUntil(seen: () => boolean): Promise<void> {
  for (let step = 0; step < 1200 && !seen(); step += 1) {
    await act(async () => {
      await vi.advanceTimersByTimeAsync(500);
    });
  }
}

beforeEach(() => {
  freshTab();
  keepFor(PRIYA.id);
  doneCalls = 0;
  vi.spyOn(crypto, 'randomUUID').mockReturnValue(KEY);
  vi.useFakeTimers({ shouldAdvanceTime: true });
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

const ROWS = WRITES.flatMap((write) =>
  Object.entries(BAD_ANSWERS).flatMap(([answer, bad]) =>
    [true, false].map((made) => ({ write, answer, bad, made, label: write.name })),
  ),
);

describe.each(ROWS)('$label: $answer, made $made', ({ write, bad, made }) => {
  it('says it cannot tell, checks again on asking, sends one key, and ends on what is so', async () => {
    const server = serve(write, bad);
    await write.open(() => {
      doneCalls += 1;
    });
    write.send();
    await giveUp();
    await until(() => screen.queryByTestId(`${write.notice}-unknown`) !== null);
    expect(screen.getByTestId(`${write.notice}-check-again`)).toBeTruthy();
    // sent again while it cannot tell: the same key, so the server would give its first outcome
    write.send();
    await giveUp();
    await until(() => screen.queryByTestId(`${write.notice}-unknown`) !== null);
    expect(server.keys).toEqual([KEY, KEY]);
    // the server can be asked now: Check again asks, and the page shows what is so
    server.status = made ? 'done' : 'none';
    fireEvent.click(screen.getByTestId(`${write.notice}-check-again`));
    if (made) {
      await passUntil(write.showsMade);
      expect(write.showsMade()).toBe(true);
    } else {
      await passUntil(() => screen.queryByTestId(`${write.notice}-not-made`) !== null);
      expect(screen.getByTestId(`${write.notice}-not-made`).textContent).toContain(
        'has not gone through so far',
      );
    }
    expect(server.keys.length).toBe(2);
  });
});
