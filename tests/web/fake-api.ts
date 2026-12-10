/**
 * A stand-in for the server in component tests: `fetch` answers `/api<path>` from a table of
 * responses, and records what was asked. Responses in `fixtures/` were saved from a freshly seeded
 * demo.
 */
import { afterEach, vi } from 'vitest';
import { contractBreak } from './contract';

/** What was sent to the fake server. */
export interface FakeCall {
  /** the path without the /api prefix */
  path: string;
  method: string;
  /** the JSON body, parsed, or a form's text fields; undefined when there was none */
  body: unknown;
  /** the request's headers, by lower-case name */
  headers: Record<string, string>;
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

/** The code the server sends with each status. */
const CODE_OF: Record<number, string> = {
  400: 'invalid_request',
  401: 'unauthenticated',
  403: 'forbidden',
  404: 'not_found',
  409: 'conflict',
  413: 'too_large',
  429: 'rate_limited',
  503: 'unavailable',
};

/** An error answer in the server's shape (`{ error, code, requestId }`). */
export function failing(status: number, error: string, extra: object = {}): () => Response {
  const code = CODE_OF[status] ?? 'internal';
  return () => Response.json({ error, code, requestId: 'req-test-1', ...extra }, { status });
}

/**
 * The JSON body, or a form's text fields (its files left out), as the server reads them against
 * the endpoint's body schema; undefined when there was none.
 */
function bodyOf(init: RequestInit | undefined): unknown {
  if (typeof init?.body === 'string') return JSON.parse(init.body);
  if (init?.body instanceof FormData) {
    const fields: Record<string, string> = {};
    for (const [name, value] of init.body.entries())
      if (typeof value === 'string') fields[name] = value;
    // a form of files alone has no body for the schema to read
    return Object.keys(fields).length ? fields : undefined;
  }
  return undefined;
}

/** Stands for the release of an answer a test holds back, until the answer is asked for. */
export const notYet = (): void => undefined;

/** Calls of the current test that the real server would refuse; any fails the test. */
const breaks: string[] = [];
afterEach(() => {
  const found = breaks.splice(0);
  if (found.length) throw new Error(`Calls the contract does not allow:\n${found.join('\n')}`);
});

/**
 * Replace `fetch` until the test ends. Unlisted paths answer 404 with the server's error shape.
 * Every call is checked against the contract (`contract.ts`).
 */
export function fakeApi(answers: Record<string, FakeAnswer>): FakeApi {
  const calls: FakeCall[] = [];
  vi.stubGlobal(
    'fetch',
    vi.fn(async (input: RequestInfo | URL, init?: RequestInit): Promise<Response> => {
      const url = typeof input === 'string' ? input : input instanceof URL ? input.href : input.url;
      const path = url.replace(/^\/api/, '');
      const headers = Object.fromEntries(new Headers(init?.headers).entries());
      const call = { path, method: init?.method ?? 'GET', body: bodyOf(init), headers };
      calls.push(call);
      const broken = contractBreak(call.method, path, call.body);
      if (broken) breaks.push(broken);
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
