/**
 * For a write sent with an idempotency key, the only answers are the server's own: a success
 * with a readable body, or a refusal (4xx) in the API's error shape. Anything else (no answer, no
 * answer in time, any 5xx, a body that is not the API's, a body cut off) cannot tell whether the
 * write was made, so the server is asked what became of the key, and the write is never sent
 * again. Every keyed write of the contract, each such answer, with the write made and not made.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import * as changeRequests from '../../src/shared/api/change-requests';
import * as drafts from '../../src/shared/api/drafts';
import * as files from '../../src/shared/api/files';
import * as workspaces from '../../src/shared/api/workspaces';
import type { EndpointSpec } from '../../src/shared/api';
import {
  type ApiError,
  errorCode,
  REFUSED_OUT_OF_REACH,
  request,
  SAVED_OUT_OF_REACH,
  WRITE_TIME_LIMIT_MS,
} from '../../src/web/api/client';
import { answering, BAD_ANSWERS } from './bad-answers';

const KEY = 'attempt-0001-of-the-test';
const MADE = { id: 77, saved: true };

/** Every endpoint of the contract that is sent with a key. */
const KEYED = Object.entries({ ...changeRequests, ...drafts, ...files, ...workspaces })
  .filter(([, value]) => (value as Partial<EndpointSpec>)?.idempotent === true)
  .map(([name, value]) => ({ name, path: (value as EndpointSpec).path.replace(/:id/g, '5') }));

const apiShaped = (status: number): Response =>
  Response.json({ error: 'Something broke.', code: 'internal', requestId: 'req-1' }, { status });

/** The answers that cannot tell (see bad-answers.ts). */
const CANNOT_TELL = BAD_ANSWERS;

interface Seen {
  writes: number;
  asks: number;
}

function serve(path: string, answer: () => Promise<Response> | null, made: boolean): Seen {
  const seen: Seen = { writes: 0, asks: 0 };
  vi.stubGlobal(
    'fetch',
    vi.fn((input: string, init?: RequestInit) => {
      const at = input.replace(/^\/api/, '');
      if (at === `/idempotency/${KEY}`) {
        seen.asks += 1;
        return Promise.resolve(
          Response.json(
            made ? { state: 'done', status: 201, body: MADE, canOpen: true } : { state: 'none' },
          ),
        );
      }
      if (at === path && init?.method === 'POST') {
        seen.writes += 1;
        // no answer in time: one that never comes, until the request gives up on it
        return answering(answer, init);
      }
      return Promise.resolve(apiShaped(404));
    }),
  );
  return seen;
}

async function settle<T>(pending: Promise<T>): Promise<{ value?: T; error?: ApiError }> {
  const outcome = pending.then(
    (value) => ({ value }),
    (error: ApiError) => ({ error }),
  );
  await vi.advanceTimersByTimeAsync(4 * WRITE_TIME_LIMIT_MS);
  return outcome;
}

beforeEach(() => {
  vi.useFakeTimers();
});
afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

it('covers every keyed write the contract has', () => {
  expect(KEYED.map((k) => k.name).toSorted()).toEqual([
    'addFile',
    'draftFromCopy',
    'editDocumentDraft',
    'editWorkbookDraft',
    'merge',
    // the editor's edits put on a newer version, saved as the editor's saves are (save-attempt.ts)
    'rebaseDraft',
    'uploadDraftVersion',
  ]);
});

describe.each(KEYED)('$name', ({ path }) => {
  const send = (): Promise<unknown> =>
    request(path, { method: 'POST', body: {}, idempotencyKey: KEY });

  describe.each(Object.entries(CANNOT_TELL))('answered with %s', (_name, answer) => {
    it('asks the server; made, its answer is the write’s, sent once', async () => {
      const seen = serve(path, answer, true);
      const { value, error } = await settle(send());
      expect(error).toBeUndefined();
      expect(value).toEqual(MADE);
      expect(seen.writes).toBe(1);
      expect(seen.asks).toBeGreaterThan(0);
    });

    it('asks the server; not made, it says so, sent once', async () => {
      const seen = serve(path, answer, false);
      const { error } = await settle(send());
      expect(error?.reason).toBe('not-made');
      expect(seen.writes).toBe(1);
    });
  });

  it('takes a success with a readable body as the answer, without asking', async () => {
    const seen = serve(path, () => Promise.resolve(Response.json(MADE, { status: 201 })), true);
    expect((await settle(send())).value).toEqual(MADE);
    expect(seen.asks).toBe(0);
  });

  it('takes a refusal in the API shape as the answer, without asking', async () => {
    const refusal = Response.json(
      {
        error: 'This draft is closed.',
        code: 'conflict',
        reason: 'draft_not_active',
        requestId: 'r',
      },
      { status: 409 },
    );
    const seen = serve(path, () => Promise.resolve(refusal), true);
    const { error } = await settle(send());
    expect(error?.reason).toBe('refused');
    expect(error?.message).toBe('This draft is closed.');
    expect(seen.asks).toBe(0);
  });
});

/**
 * Made, but the asker can no longer open what it was made in (removed from the workspace, or it
 * was deleted): the server keeps only that it was made. The caller gets plain words, never a
 * null body as if it were the answer, and nothing is sent again.
 */
describe.each(KEYED)('$name, made where the asker can no longer open it', ({ path }) => {
  function serveGone(status: number): Seen {
    const seen: Seen = { writes: 0, asks: 0 };
    vi.stubGlobal(
      'fetch',
      vi.fn((input: string, init?: RequestInit) => {
        const at = input.replace(/^\/api/, '');
        if (at === `/idempotency/${KEY}`) {
          seen.asks += 1;
          return Promise.resolve(
            Response.json({ state: 'done', status, body: null, canOpen: false }),
          );
        }
        if (at === path && init?.method === 'POST') seen.writes += 1;
        return Promise.reject(new TypeError('Failed to fetch'));
      }),
    );
    return seen;
  }
  const send = (): Promise<unknown> =>
    request(path, { method: 'POST', body: {}, idempotencyKey: KEY });

  it('says it was saved and can no longer be opened, sent once', async () => {
    const seen = serveGone(201);
    const { value, error } = await settle(send());
    expect(value).toBeUndefined();
    expect(error?.reason).toBe('out-of-reach');
    expect(error?.message).toBe(SAVED_OUT_OF_REACH);
    expect(seen.writes).toBe(1);
  });

  it('says it did not go through and what it was for can no longer be opened', async () => {
    serveGone(409);
    const { value, error } = await settle(send());
    expect(value).toBeUndefined();
    expect(error?.reason).toBe('out-of-reach');
    expect(error?.message).toBe(REFUSED_OUT_OF_REACH);
  });
});

/**
 * A write that ran out of time (503 `timed_out`, in the API's shape) is still asked about: it
 * may have been made as it stopped. Made, its answer is the write's; not made, the person is told
 * it ran out of time, in the server's words (what to try instead), not only that nothing was done.
 */
describe.each(KEYED)('$name, run out of time', ({ path }) => {
  const RAN_OUT = 'This ran out of time. Ask again to try again, or try a smaller file.';
  const ranOut = (): Promise<Response> =>
    Promise.resolve(
      Response.json({ error: RAN_OUT, code: 'timed_out', requestId: 'r' }, { status: 503 }),
    );
  const send = (): Promise<unknown> =>
    request(path, { method: 'POST', body: {}, idempotencyKey: KEY });

  it('made: the answer is the write’s', async () => {
    serve(path, ranOut, true);
    expect((await settle(send())).value).toEqual(MADE);
  });

  it('not made: says it ran out of time, in the server’s words, sent once', async () => {
    const seen = serve(path, ranOut, false);
    const { error } = await settle(send());
    expect(error?.message).toBe(RAN_OUT);
    expect(errorCode(error as ApiError)).toBe('timed_out');
    expect(seen.writes).toBe(1);
    expect(seen.asks).toBeGreaterThan(0);
  });
});
