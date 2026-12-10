/**
 * Results of engine work kept by the request thread, so a page asked for
 * again is answered without a worker (D13). Every task is a function of its
 * arguments, which name files by content hash, so the arguments are the key
 * and an entry can never go stale. Bounded by bytes; a model's or a diff's
 * JSON is counted exactly.
 */
import type { EngineWork, TaskArgs, TaskName, TaskResult } from '../work/engine-work';
import { ByteLru } from '../work/lru';

export class Results {
  private readonly cache: ByteLru<unknown>;

  constructor(
    private readonly engine: EngineWork,
    budget: number,
  ) {
    this.cache = new ByteLru(budget);
  }

  /** A task's result, computed once while it stays cached; callers at the same moment share it. */
  of<N extends TaskName>(name: N, args: TaskArgs<N>): Promise<TaskResult<N>> {
    const key = `${name}:${JSON.stringify(args)}`;
    return this.cache.getOrCompute(key, () => this.engine.run(name, args)) as Promise<
      TaskResult<N>
    >;
  }

  /** The bytes held now. */
  get bytes(): number {
    return this.cache.bytes;
  }
}
