/**
 * A stand-in for the server in component tests: `fetch` answers `/api<path>` from a table of
 * responses, and records what was asked. Responses in `fixtures/` were saved from a freshly seeded
 * demo.
 */
import { vi } from 'vitest';

/** A JSON body to send with 200, or a full response for anything else. */
export type FakeAnswer = unknown | Response;

export interface FakeApi {
  /** the paths requested, in order, without the /api prefix */
  requests: string[];
}

/** Replace `fetch` until the test ends. Unlisted paths answer 404 with the server's error shape. */
export function fakeApi(answers: Record<string, FakeAnswer>): FakeApi {
  const requests: string[] = [];
  vi.stubGlobal(
    'fetch',
    vi.fn(async (input: RequestInfo | URL): Promise<Response> => {
      const url = typeof input === 'string' ? input : input instanceof URL ? input.href : input.url;
      const path = url.replace(/^\/api/, '');
      requests.push(path);
      if (!(path in answers)) return Response.json({ error: 'Not found.' }, { status: 404 });
      const answer = answers[path];
      return answer instanceof Response ? answer : Response.json(answer);
    }),
  );
  return { requests };
}
