/**
 * Reading a download's body is part of the request: a download that fails anywhere from sending to
 * its last byte is said in plain words, through the one path every request's failure takes, never
 * as the browser's own ("Failed to fetch", "network error"). A body that stops arriving runs out of
 * the same time as an answer that never comes. The table cuts a download at each stage.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { ApiError, READ_TIME_LIMIT_MS, requestBlob, requestFile } from '../../src/web/api/client';

const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const BYTES = new TextEncoder().encode('PK the workbook’s bytes');

/** A body that sends `first` bytes, then fails (or, with `stall`, never sends another). */
function body(first: number, stall = false): ReadableStream<Uint8Array> {
  return new ReadableStream({
    start(controller) {
      if (first > 0) controller.enqueue(BYTES.slice(0, first));
      if (!stall) controller.error(new TypeError('network error'));
    },
  });
}

const headers = {
  'content-type': XLSX,
  'content-disposition': "attachment; filename*=UTF-8''Model%20v3.xlsx",
};

/** Each stage a download can fail at: what the browser gets, and what the person reads. */
const STAGES: {
  stage: string;
  answer: (init: RequestInit | undefined) => Promise<Response>;
  words: RegExp;
}[] = [
  {
    stage: 'before any answer',
    answer: () => Promise.reject(new TypeError('Failed to fetch')),
    words: /could not be reached/,
  },
  {
    stage: 'no answer in time',
    answer: (init) =>
      new Promise((_resolve, reject) => {
        init?.signal?.addEventListener('abort', () => reject(new DOMException('', 'AbortError')));
      }),
    words: /took too long/,
  },
  {
    stage: 'a refusal from a proxy, not in the API’s shape',
    answer: () => Promise.resolve(new Response('<html>Bad gateway</html>', { status: 502 })),
    words: /could not complete this \(502/,
  },
  {
    stage: 'the headers, then not one byte',
    answer: () => Promise.resolve(new Response(body(0), { status: 200, headers })),
    words: /cut off/,
  },
  {
    stage: 'the headers and part of the file',
    answer: () => Promise.resolve(new Response(body(6), { status: 200, headers })),
    words: /cut off/,
  },
  {
    stage: 'part of the file, then nothing more in time',
    answer: () => Promise.resolve(new Response(body(6, true), { status: 200, headers })),
    words: /took too long/,
  },
];

const READERS = {
  requestFile: () => requestFile('/versions/14/download', 'version.xlsx'),
  requestBlob: () => requestBlob('/demo-files/model.xlsx'),
};

beforeEach(() => {
  vi.useFakeTimers({ shouldAdvanceTime: true });
});
afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

describe.each(Object.entries(READERS))('%s', (_name, read) => {
  it.each(STAGES)('cut $stage: said in plain words', async ({ answer, words }) => {
    vi.stubGlobal(
      'fetch',
      vi.fn((_url: string, init?: RequestInit) => answer(init)),
    );
    const caught = read().then(
      () => null,
      (e: unknown) => e,
    );
    await vi.advanceTimersByTimeAsync(READ_TIME_LIMIT_MS + 1000);
    const error = await caught;
    expect(error).toBeInstanceOf(ApiError);
    expect((error as ApiError).message).toMatch(words);
    expect((error as ApiError).message).not.toMatch(/Failed to fetch|network error/i);
  });

  it('whole: the file, as the server names it', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(() => Promise.resolve(new Response(BYTES, { status: 200, headers }))),
    );
    const got = await read();
    expect(got.size).toBe(BYTES.length);
    if (got instanceof File) expect(got.name).toBe('Model v3.xlsx');
  });
});
