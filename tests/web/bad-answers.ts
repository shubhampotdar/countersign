/**
 * The answers to a keyed write that cannot tell whether it was made, as the browser would get
 * them; null for none in time (the request gives up on it).
 */
const apiShaped = (status: number): Response =>
  Response.json({ error: 'Something broke.', code: 'internal', requestId: 'req-1' }, { status });

const cutOff = (): Response =>
  new Response(
    new ReadableStream({
      start(controller) {
        controller.enqueue(new TextEncoder().encode('{"id": 7'));
        controller.error(new TypeError('network error'));
      },
    }),
    { status: 201, headers: { 'content-type': 'application/json' } },
  );

export const BAD_ANSWERS: Record<string, () => Promise<Response> | null> = {
  'no answer': () => Promise.reject(new TypeError('Failed to fetch')),
  'no answer in time': () => null,
  '500 in the API shape': () => Promise.resolve(apiShaped(500)),
  '502 from a proxy': () =>
    Promise.resolve(new Response('<html>Bad gateway</html>', { status: 502 })),
  '503 with no body': () => Promise.resolve(new Response('', { status: 503 })),
  '4xx that is not the API shape': () =>
    Promise.resolve(new Response('<html>Too large</html>', { status: 413 })),
  'a success whose body is not JSON': () =>
    Promise.resolve(new Response('<html>ok</html>', { status: 201 })),
  'a success whose body is cut off': () => Promise.resolve(cutOff()),
};

/** `answer`, or (null) one that never comes until the request gives up on it. */
export function answering(
  answer: () => Promise<Response> | null,
  init: RequestInit | undefined,
): Promise<Response> {
  return (
    answer() ??
    new Promise((_resolve, reject) => {
      init?.signal?.addEventListener('abort', () => reject(new DOMException('', 'AbortError')));
    })
  );
}
