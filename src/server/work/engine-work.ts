/**
 * Engine work as the request thread sees it (D12): named tasks, run in a
 * worker by the pool, or in this thread by `InlineWork` in scripts and tests.
 * The request thread never calls the engine itself; it names files by content
 * hash and gets plain results back.
 */
import type { DEMO_TASKS } from '../demo/tasks';
import { Refusal } from '../errors';
import { RemoteError } from '../log';
import type { Envelope } from './protocol';
import type { TASKS } from './tasks';
import type { RowKey } from '../../shared/api/files';

type Table = typeof TASKS & typeof DEMO_TASKS;
export type TaskName = keyof Table;
/**
 * A task's argument; with `rowKeys`, the columns its comparisons match rows by (E5): a task
 * comparing versions of one file is given that file's keys (`keysFor`), and runs with them.
 */
export type TaskArgs<N extends TaskName> = Parameters<Table[N]>[1] & {
  rowKeys?: readonly RowKey[];
};
export type TaskResult<N extends TaskName> = Awaited<ReturnType<Table[N]>>;

export interface EngineWork {
  run<N extends TaskName>(name: N, args: TaskArgs<N>): Promise<TaskResult<N>>;
  /** whether tasks can run: false once closed or when no worker is alive */
  ready(): boolean;
  /** wait for running tasks, then stop */
  close(): Promise<void>;
  /** stop now: drop waiting tasks and stop running ones (the shutdown deadline) */
  destroy(): Promise<void>;
}

/** A task's value, or the error its envelope describes. */
export function opened<T>(envelope: Envelope<T>): T {
  if (envelope.ok) return envelope.value;
  if ('refusal' in envelope) {
    const { code, message, cause } = envelope.refusal;
    throw new Refusal(code, message, {}, cause ? { cause: new RemoteError(cause) } : undefined);
  }
  throw new RemoteError(envelope.failure);
}
