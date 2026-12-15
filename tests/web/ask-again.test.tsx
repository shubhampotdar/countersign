// @vitest-environment jsdom
/**
 * Every loop that asks the server again, driven over six rounds with the answer unchanged, then
 * changed, then a failure, then the person leaving. A loop that stops after one unchanged answer
 * leaves Merge held for good; one that keeps going after the page is left costs the server for
 * nothing.
 */
import { act, fireEvent, render, screen } from '@testing-library/react';
import { MemoryRouter } from 'react-router-dom';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { MergePreview } from '../../src/shared/api/change-requests';
import { forDecisions } from './merge-preview-answer';
import { App } from '../../src/web/App';
import { ASK_AGAIN_MOST_MS, askAgainGap } from '../../src/web/api/useAskAgain';
import { ToastProvider } from '../../src/web/toast';
import { failing, fakeApi, type FakeCall } from './fake-api';
import bootstrap from './fixtures/bootstrap.json';
import crFixture from './fixtures/change-requests-5.json';
import { INSTANCE, PRIYA } from './instances';

afterEach(() => vi.useRealTimers());

const OWNER = {
  role: 'owner',
  actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
  refusals: {},
};
const CHECKING = 'Checking the merged file. Merging waits until this check is done.';
const ROUNDS = 6;
const LONG_AFTER = 60_000;

async function tick(ms: number): Promise<void> {
  await act(async () => {
    await vi.advanceTimersByTimeAsync(ms);
  });
}

function previewOf(checking: boolean): MergePreview {
  return forDecisions(
    {
      mainVersionId: 50,
      draftVersionId: 60,
      mainMoved: false,
      checkingMergedFile: checking,
      conflicts: [],
      unresolved: 0,
      stats: null,
      notCarried: null,
      impact: null,
      writer: null,
      interactions: null,
      blockers: checking ? [CHECKING] : [],
      approvals: 1,
      required: 1,
      rule: null,
      notices: [],
    },
    {},
  );
}

const requestOf = (checking: boolean): unknown => ({
  ...crFixture,
  access: OWNER,
  checkingMergedFile: checking,
  blockers: checking ? [CHECKING] : [],
});

interface Loop {
  name: string;
  page: string;
  /** the path the loop asks again */
  asks: string;
  answer: (checking: boolean) => unknown;
}

const LOOPS: readonly Loop[] = [
  { name: 'the change request page', page: '/cr/5', asks: '/change-requests/5', answer: requestOf },
  {
    name: 'the merge page',
    page: '/cr/5/merge',
    asks: '/change-requests/5/merge-preview',
    answer: previewOf,
  },
];

/** What the asked path answers on its nth ask (1-based); the page's other reads answer as usual. */
type Script = (n: number) => unknown;

function open(loop: Loop, script: Script): { calls: FakeCall[]; unmount: () => void } {
  vi.useFakeTimers({ shouldAdvanceTime: true });
  let n = 0;
  const answers: Record<string, unknown> = {
    '/instance': INSTANCE,
    '/me': PRIYA,
    '/bootstrap': bootstrap,
    '/change-requests/5': requestOf(false),
    '/change-requests/5/timeline': { items: [], nextCursor: null, users: {} },
    '/change-requests/5/threads': { items: [], nextCursor: null, users: {} },
    [loop.asks]: () => {
      n += 1;
      return script(n);
    },
  };
  const api = fakeApi(answers);
  const { unmount } = render(
    <MemoryRouter initialEntries={[loop.page]}>
      <ToastProvider>
        <App />
      </ToastProvider>
    </MemoryRouter>,
  );
  return { calls: api.calls, unmount };
}

const asked = (calls: FakeCall[], path: string): number =>
  calls.filter((c) => c.path === path).length;

/** A real wait, for the pages' modules to load: kept before the timers are faked. */
const realSetTimeout = globalThis.setTimeout;
const realWait = (ms: number): Promise<void> =>
  new Promise((resolve) => {
    realSetTimeout(resolve, ms);
  });

/** Lets the app start and load until the path has been asked for once (none of its own gaps pass). */
async function untilFirstAsk(calls: FakeCall[], path: string): Promise<void> {
  for (let step = 0; step < 300 && asked(calls, path) === 0; step += 1) {
    await act(async () => {
      await realWait(10);
    });
  }
  await tick(1);
}

/** The first answer, then six more asks while the answer stays "still checking". */
async function sixUnchangedRounds(loop: Loop, calls: FakeCall[]): Promise<void> {
  await untilFirstAsk(calls, loop.asks);
  expect(asked(calls, loop.asks)).toBe(1);
  for (let round = 0; round < ROUNDS; round += 1) {
    await tick(askAgainGap(round));
    expect(asked(calls, loop.asks), `ask ${round + 2}`).toBe(round + 2);
  }
  expect(screen.getByText(CHECKING, { exact: false })).toBeTruthy();
}

describe.each(LOOPS)('asking again on $name', (loop) => {
  it('goes on over six unchanged answers, then stops once the check is done', async () => {
    const { calls } = open(loop, (n) => loop.answer(n <= ROUNDS + 1));
    await sixUnchangedRounds(loop, calls);
    await tick(askAgainGap(ROUNDS));
    expect(asked(calls, loop.asks)).toBe(ROUNDS + 2);
    await tick(LONG_AFTER);
    expect(asked(calls, loop.asks)).toBe(ROUNDS + 2);
    expect(screen.queryByText(CHECKING, { exact: false })).toBeNull();
  });

  it('stops on a failure, and Try again starts it again', async () => {
    const { calls } = open(loop, (n) =>
      n === ROUNDS + 2 ? failing(503, 'The server is busy.')() : loop.answer(true),
    );
    await sixUnchangedRounds(loop, calls);
    await tick(askAgainGap(ROUNDS));
    expect(asked(calls, loop.asks)).toBe(ROUNDS + 2);
    await tick(LONG_AFTER);
    expect(asked(calls, loop.asks)).toBe(ROUNDS + 2);
    fireEvent.click(screen.getByRole('button', { name: 'Try again' }));
    await tick(50);
    expect(asked(calls, loop.asks)).toBe(ROUNDS + 3);
    await tick(ASK_AGAIN_MOST_MS);
    expect(asked(calls, loop.asks)).toBe(ROUNDS + 4);
  });

  it('stops when the person leaves', async () => {
    const { calls, unmount } = open(loop, () => loop.answer(true));
    await sixUnchangedRounds(loop, calls);
    unmount();
    await tick(LONG_AFTER);
    expect(asked(calls, loop.asks)).toBe(ROUNDS + 1);
  });
});

describe('the unread count', () => {
  const COUNT = '/me/notifications/unread-count';
  const MINUTE = 60_000;

  it('is asked each minute whatever it says, and no more after leaving', async () => {
    vi.useFakeTimers({ shouldAdvanceTime: true });
    let n = 0;
    const api = fakeApi({
      '/instance': INSTANCE,
      '/me': PRIYA,
      '/bootstrap': bootstrap,
      '/change-requests/5': requestOf(false),
      '/change-requests/5/timeline': { items: [], nextCursor: null, users: {} },
      '/change-requests/5/threads': { items: [], nextCursor: null, users: {} },
      [COUNT]: () => {
        n += 1;
        // six the same, then changed, then a failure, then the same again
        if (n === ROUNDS + 3) return failing(503, 'The server is busy.')();
        return { unread: n <= ROUNDS + 1 ? 2 : 5 };
      },
    });
    const { unmount } = render(
      <MemoryRouter initialEntries={['/cr/5']}>
        <ToastProvider>
          <App />
        </ToastProvider>
      </MemoryRouter>,
    );
    await untilFirstAsk(api.calls, COUNT);
    const first = asked(api.calls, COUNT);
    for (let round = 1; round <= ROUNDS + 3; round += 1) {
      await tick(MINUTE);
      expect(asked(api.calls, COUNT), `minute ${round}`).toBe(first + round);
    }
    unmount();
    await tick(10 * MINUTE);
    expect(asked(api.calls, COUNT)).toBe(first + ROUNDS + 3);
  });
});
