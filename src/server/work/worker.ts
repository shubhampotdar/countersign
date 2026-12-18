/**
 * An engine worker (D12): a thread that runs one task at a time from the
 * pool, with its own cache of parsed files. Started by pool.ts with the
 * settings in protocol.ts.
 */
import { move, transferableSymbol, valueSymbol, workerData } from 'piscina';
import { DiskBlobStore } from '../blobs/disk-blob-store';
import type { TaskMessage, WorkerSettings } from './protocol';
import { ModelStore } from './tasks/context';
import { runTask, TASKS, type TaskTable } from './tasks';

const settings = workerData as WorkerSettings;
const blobs = new DiskBlobStore(settings.blobDir);
const ctx = {
  blobs,
  limits: settings.limits,
  models: new ModelStore(blobs, settings.limits, settings.modelCacheBytes),
};
// the demo's task exists in a worker only in demo mode
const table: Promise<TaskTable> = settings.demo
  ? import('../demo/tasks').then((demo) => ({ ...TASKS, ...demo.DEMO_TASKS }))
  : Promise.resolve(TASKS);

/** A byte array that owns all of its memory, so it can be moved rather than copied. */
const own = (v: unknown): v is Uint8Array =>
  v instanceof Uint8Array &&
  v.byteOffset === 0 &&
  v.buffer instanceof ArrayBuffer &&
  v.byteLength === v.buffer.byteLength;

/** Byte arrays in a result that own their memory. */
function movable(value: unknown): ArrayBuffer[] {
  if (own(value)) return [value.buffer as ArrayBuffer];
  if (typeof value !== 'object' || value === null) return [];
  return Object.values(value).flatMap((v) => (own(v) ? [v.buffer as ArrayBuffer] : []));
}

export default async function run(message: TaskMessage): Promise<unknown> {
  // the time limit counts from here, not from when the task was queued
  message.started?.postMessage('started');
  message.started?.close();
  const before = { parses: ctx.models.parses, folds: ctx.models.folds };
  // whatever the outcome: a refusal or a failure is charged as a success is
  const envelope = {
    ...(await runTask(await table, ctx, message.name, message.args)),
    parsed: ctx.models.parses - before.parses,
    folded: ctx.models.folds - before.folds,
  };
  const transfer = envelope.ok ? movable(envelope.value) : [];
  if (!transfer.length) return envelope;
  // moved, not copied: a model's JSON can be tens of megabytes
  return move({ [transferableSymbol]: transfer, [valueSymbol]: envelope } as never);
}
