/**
 * Two requests asking for the same engine result share one run. The run is
 * dropped only when nobody waits for it any more: one requester closing its
 * page must not fail the other's.
 */
import { expect, it } from 'vitest';
import type { EngineWork } from '../../src/server/work/engine-work';
import { asRequest, currentRequest } from '../../src/server/work/request-context';
import { Results } from '../../src/server/workflow/results';

const nothing = (): void => undefined;

/** An engine whose one task finishes when told to, and fails at once if its request has gone. */
function slowEngine() {
  let runs = 0;
  let finish: () => void = nothing;
  const signals: AbortSignal[] = [];
  const engine = {
    run: () => {
      runs++;
      const signal = currentRequest()?.signal;
      if (signal) signals.push(signal);
      return new Promise((resolve, reject) => {
        finish = () => resolve('done');
        signal?.addEventListener('abort', () => reject(new Error('nobody waits')), { once: true });
      });
    },
  } as unknown as EngineWork;
  return { engine, runs: () => runs, finish: () => finish(), signals };
}

const request = (who: string) => {
  const gone = new AbortController();
  return { gone, context: { person: () => who, signal: gone.signal } };
};

it('keeps a shared run going for the second requester when the first closes its page', async () => {
  const work = slowEngine();
  const results = new Results(work.engine, 1_000_000);
  const a = request('ana');
  const b = request('ben');
  const first = asRequest(a.context, () =>
    results.of('closest', { kind: 'xlsx', blob: 'x', candidates: [] }),
  );
  const second = asRequest(b.context, () =>
    results.of('closest', { kind: 'xlsx', blob: 'x', candidates: [] }),
  );
  first.catch(() => undefined);
  a.gone.abort();
  work.finish();
  await expect(second).resolves.toBe('done');
  expect(work.runs()).toBe(1);
});

it('drops a shared run once everyone waiting for it has gone', async () => {
  const work = slowEngine();
  const results = new Results(work.engine, 1_000_000);
  const a = request('ana');
  const b = request('ben');
  const waits = [a, b].map((r) =>
    asRequest(r.context, () => results.of('closest', { kind: 'xlsx', blob: 'y', candidates: [] })),
  );
  for (const w of waits) w.catch(() => undefined);
  a.gone.abort();
  expect(work.signals[0].aborted).toBe(false);
  b.gone.abort();
  expect(work.signals[0].aborted).toBe(true);
  await expect(waits[1]).rejects.toThrow('nobody waits');
  // and asked again, it runs again rather than answering with the dropped run
  const c = request('cy');
  const again = asRequest(c.context, () =>
    results.of('closest', { kind: 'xlsx', blob: 'y', candidates: [] }),
  );
  work.finish();
  await expect(again).resolves.toBe('done');
  expect(work.runs()).toBe(2);
});
