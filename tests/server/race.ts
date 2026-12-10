/**
 * Two operations at the same moment, made repeatable: `first` runs until it
 * hands its first task to the engine (the await where a real request yields
 * to others), `second` runs to its end there, then `first` goes on. This is
 * the worst interleaving for a check made before an await and a write made
 * after it.
 */
import type { EngineWork } from '../../src/server/work/engine-work';

export async function meanwhile<A, B>(
  engine: EngineWork,
  first: () => Promise<A>,
  second: () => Promise<B>,
  /** pause at this task only; any task when left out */
  task?: string,
): Promise<{ first: PromiseSettledResult<A>; second: PromiseSettledResult<B>; paused: boolean }> {
  const run = engine.run.bind(engine);
  let started = false;
  let secondDone: Promise<PromiseSettledResult<B>> | undefined;
  engine.run = (async (name: string, args: unknown) => {
    if (!started && (task === undefined || name === task)) {
      // set before `second` starts, since it calls the engine too
      started = true;
      secondDone = settle(second());
      await secondDone;
    }
    return run(name as never, args as never);
  }) as EngineWork['run'];
  try {
    const firstResult = await settle(first());
    const paused = secondDone !== undefined;
    const secondResult = await (secondDone ?? settle(second()));
    return { first: firstResult, second: secondResult, paused };
  } finally {
    engine.run = run;
  }
}

async function settle<T>(p: Promise<T>): Promise<PromiseSettledResult<T>> {
  try {
    return { status: 'fulfilled', value: await p };
  } catch (reason) {
    return { status: 'rejected', reason };
  }
}
