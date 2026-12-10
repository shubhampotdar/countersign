/**
 * Two requests asking for the same engine result share one run. The run is
 * dropped only when nobody waits for it any more: one requester closing its
 * page must not fail the other's.
 */
import { afterEach, describe, expect, it, vi } from 'vitest';
import { HttpError } from '../../src/server/errors';
import type { EngineWork } from '../../src/server/work/engine-work';
import { asRequest, currentRequest } from '../../src/server/work/request-context';
import { FAILURE_KEPT_MS, Results } from '../../src/server/workflow/results';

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

/** An engine that fails every task with what `fail` makes, counting runs. */
function failingWith(fail: () => unknown) {
  let runs = 0;
  const engine = {
    run: () => {
      runs++;
      return Promise.reject(fail());
    },
  } as unknown as EngineWork;
  return { results: new Results(engine, 1_000_000), runs: () => runs };
}
const args = (blob: string) => ({ kind: 'xlsx' as const, blob, candidates: [] });

const ask = (results: Results, blob: string, again = false) =>
  asRequest({ ...request('ana').context, askingAgain: again }, () =>
    results.of('closest', args(blob)),
  ).catch((e: unknown) => e);

describe('a failure, remembered', () => {
  afterEach(() => vi.restoreAllMocks());

  it('for as long as a success when it follows from the work, until the work changes', async () => {
    const tooLarge = new HttpError('too_large', 'Over the limit.');
    const { results, runs } = failingWith(() => tooLarge);
    expect(await ask(results, 'a')).toBe(tooLarge);
    expect(await ask(results, 'a', true)).toBe(tooLarge);
    vi.spyOn(Date, 'now').mockReturnValue(Date.now() + 24 * 3600_000);
    expect(await ask(results, 'a')).toBe(tooLarge);
    expect(runs()).toBe(1);
    expect(results.known('closest', args('a'))).toEqual({ ok: false, error: tooLarge });
    await ask(results, 'b');
    expect(runs()).toBe(2);
  });

  it('for a minute when it may not happen again, and tried again at once when asked again', async () => {
    const { results, runs } = failingWith(() => new Error('Terminating worker thread'));
    await ask(results, 'a');
    await ask(results, 'a');
    expect(runs()).toBe(1);
    await ask(results, 'a', true);
    expect(runs()).toBe(2);
    vi.spyOn(Date, 'now').mockReturnValue(Date.now() + FAILURE_KEPT_MS);
    expect(results.known('closest', args('a'))).toBeUndefined();
    await ask(results, 'a');
    expect(runs()).toBe(3);
  });

  it('not at all when it is about the moment or the asker', async () => {
    for (const code of ['unavailable', 'rate_limited', 'not_found'] as const) {
      const { results, runs } = failingWith(() => new HttpError(code, 'Not now.'));
      await ask(results, 'a');
      await ask(results, 'a');
      expect(runs(), code).toBe(2);
    }
  });
});
