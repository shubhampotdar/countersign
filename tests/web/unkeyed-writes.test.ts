/**
 * A write sent without a key (a comment, a review, a reply) whose answer cannot be read may or may
 * not have been made, and cannot be asked about. So what the page shows is read again before
 * anything is offered to send again, and the words say why; the server's own answer (a success,
 * or a refusal in the API's shape) needs nothing read again.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { onMaybeChanged, request, WRITE_TIME_LIMIT_MS } from '../../src/web/api/client';
import { answering, BAD_ANSWERS } from './bad-answers';

const COMMENT = '/change-requests/5/comments';

let readAgain = 0;
let stop: () => void = () => undefined;
beforeEach(() => {
  vi.useFakeTimers();
  readAgain = 0;
  stop = onMaybeChanged(() => {
    readAgain += 1;
  });
});
afterEach(() => {
  stop();
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

function serve(answer: () => Promise<Response> | null): void {
  vi.stubGlobal(
    'fetch',
    vi.fn((_input: string, init?: RequestInit) => answering(answer, init)),
  );
}

async function post(): Promise<Error | null> {
  const sent = request(COMMENT, { method: 'POST', body: { body: 'Looks right.' } }).then(
    () => null,
    (e: Error) => e,
  );
  await vi.advanceTimersByTimeAsync(2 * WRITE_TIME_LIMIT_MS);
  return sent;
}

describe.each(Object.entries(BAD_ANSWERS))('a comment answered with %s', (_answer, bad) => {
  it('reads the page again once, and says to check it before sending again', async () => {
    serve(bad);
    const error = await post();
    expect(readAgain).toBe(1);
    expect(error?.message).toMatch(/may or may not have gone through/);
    expect(error?.message).toMatch(/loaded again/);
  });
});

it.each([
  ['made', () => Response.json({ id: 1 }, { status: 201 })],
  [
    'refused in the API’s shape',
    () =>
      Response.json(
        { error: 'Too long.', code: 'invalid_request', requestId: 'r' },
        { status: 400 },
      ),
  ],
])('a comment %s: nothing is read again', async (_how, answer) => {
  serve(() => Promise.resolve(answer()));
  await post();
  expect(readAgain).toBe(0);
});

it('keeps the server’s words and when to try again, from an answer not quite in its shape', async () => {
  serve(() =>
    Promise.resolve(
      Response.json(
        { error: 'Too many comments.', code: 'rate_limited' },
        { status: 429, headers: { 'retry-after': '60' } },
      ),
    ),
  );
  const error = await post();
  expect(error?.message).toMatch(/^Too many comments\. /);
  expect(error).toMatchObject({ retryAfterSeconds: 60 });
});
