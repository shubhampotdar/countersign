/**
 * Engine work in this thread, for scripts (the seed, developer tools) and
 * tests, where nothing waits on the event loop. Arguments and results are
 * copied as they would be between threads, so what works here works in a worker.
 */
import { currentRequest } from './request-context';
import { DiskBlobStore } from '../blobs/disk-blob-store';
import {
  type EngineWork,
  opened,
  type TaskArgs,
  type TaskName,
  type TaskResult,
} from './engine-work';
import type { WorkerSettings } from './protocol';
import { ModelStore, type WorkContext } from './tasks/context';
import { runTask, TASKS, type TaskTable } from './tasks';

export class InlineWork implements EngineWork {
  private readonly ctx: WorkContext;
  private readonly table: Promise<TaskTable>;
  private closed = false;

  constructor(settings: WorkerSettings) {
    const blobs = new DiskBlobStore(settings.blobDir);
    this.ctx = {
      blobs,
      limits: settings.limits,
      models: new ModelStore(blobs, settings.limits, settings.modelCacheBytes),
    };
    this.table = settings.demo
      ? import('../demo/tasks').then((demo) => ({ ...TASKS, ...demo.DEMO_TASKS }))
      : Promise.resolve(TASKS);
  }

  async run<N extends TaskName>(name: N, args: TaskArgs<N>): Promise<TaskResult<N>> {
    const before = { parses: this.ctx.models.parses, folds: this.ctx.models.folds };
    const envelope = await runTask(await this.table, this.ctx, name, structuredClone(args));
    // as a worker's are (pool.ts)
    const parsed = this.ctx.models.parses - before.parses;
    if (parsed) currentRequest()?.chargeParses?.(parsed);
    const folded = this.ctx.models.folds - before.folds;
    if (folded) currentRequest()?.chargeFinds?.(folded);
    return opened(structuredClone(envelope)) as TaskResult<N>;
  }

  ready(): boolean {
    return !this.closed;
  }

  close(): Promise<void> {
    this.closed = true;
    return Promise.resolve();
  }

  destroy(): Promise<void> {
    return this.close();
  }
}
