/**
 * A stand-in for the server in component tests: `fetch` answers `/api<path>` from a table of
 * responses, and records what was asked. Responses in `fixtures/` were saved from a freshly seeded
 * demo.
 */
import { vi } from 'vitest';

/** What was sent to the fake server. */
export interface FakeCall {
  /** the path without the /api prefix */
  path: string;
  method: string;
  /** the JSON body, parsed; undefined when there was none */
  body: unknown;
}

/**
 * A JSON body to send with 200, a full response for anything else, or a function of the call
 * that returns either (for answers that change, or a response sent more than once).
 */
export type FakeAnswer = unknown;

export interface FakeApi {
  /** every request, in order */
  calls: FakeCall[];
}

/** An error answer in the server's shape (`{ error, code, requestId }`). */
export function failing(status: number, error: string, extra: object = {}): () => Response {
  return () => Response.json({ error, code: 'x', requestId: 'req-test-1', ...extra }, { status });
}

function bodyOf(init: RequestInit | undefined): unknown {
  return typeof init?.body === 'string' ? JSON.parse(init.body) : undefined;
}

/** Stands for the release of an answer a test holds back, until the answer is asked for. */
export const notYet = (): void => undefined;

/** Replace `fetch` until the test ends. Unlisted paths answer 404 with the server's error shape. */
export function fakeApi(answers: Record<string, FakeAnswer>): FakeApi {
  const calls: FakeCall[] = [];
  vi.stubGlobal(
    'fetch',
    vi.fn(async (input: RequestInfo | URL, init?: RequestInit): Promise<Response> => {
      const url = typeof input === 'string' ? input : input instanceof URL ? input.href : input.url;
      const path = url.replace(/^\/api/, '');
      const call = { path, method: init?.method ?? 'GET', body: bodyOf(init) };
      calls.push(call);
      if (!(path in answers)) return Response.json({ error: 'Not found.' }, { status: 404 });
      const listed = answers[path];
      // a function in the table is always an answer maker; the table's type cannot say so
      // (an answer maker may return a promise, for an answer a test releases later)
      const answer: unknown = await (typeof listed === 'function'
        ? (listed as (c: FakeCall) => unknown)(call)
        : listed);
      return answer instanceof Response ? answer : Response.json(answer);
    }),
  );
  return { calls };
}
