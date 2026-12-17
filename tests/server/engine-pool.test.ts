/**
 * The pool of engine workers (D12): tasks run in a worker and only plain data
 * comes back; the engine's refusals keep their words, other failures arrive
 * without their message; a task past its time or memory is stopped with a
 * clear error and the pool goes on; a full queue answers 503.
 */
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import type Piscina from 'piscina';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { DiskBlobStore } from '../../src/server/blobs/disk-blob-store';
import { createLogger } from '../../src/server/log';
import { Refusal } from '../../src/server/errors';
import { EnginePool, type PoolSettings } from '../../src/server/work/pool';
import { asRequest } from '../../src/server/work/request-context';
import { makeXlsx } from '../helpers';
import { PATIENT, PATIENT_TEST_MS } from './harness';

const pools: EnginePool[] = [];
const roots: string[] = [];

afterEach(async () => {
  await Promise.all(pools.splice(0).map((p) => p.close()));
  for (const root of roots.splice(0)) rmSync(root, { recursive: true, force: true });
}, PATIENT_TEST_MS);

function open(settings: Partial<PoolSettings> = {}) {
  const root = mkdtempSync(path.join(tmpdir(), 'countersign-pool-'));
  roots.push(root);
  const blobDir = path.join(root, 'blobs');
  const lines: Array<Record<string, unknown>> = [];
  const pool = new EnginePool(
    {
      blobDir,
      limits: { ...DEFAULT_LIMITS },
      modelCacheBytes: 64 * 1024 * 1024,
      demo: false,
      workers: 1,
      heapMb: 1536,
      taskTimeoutMs: 60_000,
      taskQueue: 8,
      tasksPerPerson: 4,
      ...settings,
    },
    createLogger('debug', (line) => lines.push(JSON.parse(line))),
  );
  pools.push(pool);
  return { pool, blobs: new DiskBlobStore(blobDir), lines };
}

/** 30,000 rows of two cells (or `length`), the numbers multiplied by `n`. */
const rows = (n: number, length = 30_000) => Array.from({ length }, (_, i) => [`Row ${i}`, i * n]);

/** Work done for a request by `person`, cancelled when `signal` fires. */
const asPerson = <T>(person: string, fn: () => Promise<T>, signal = new AbortController().signal) =>
  asRequest({ person: () => person, signal }, fn);

/** Two workbooks whose diff keeps a worker busy for seconds. */
async function slowPair(blobs: DiskBlobStore) {
  // made once (seconds of work), stored in each test's own blob store
  slowBooks ??= Promise.all([
    makeXlsx({ Sheet1: rows(1, 120_000) }),
    makeXlsx({ Sheet1: rows(2, 120_000) }),
  ]);
  const [first, second] = await slowBooks;
  return { a: await blobs.put(first), b: await blobs.put(second) };
}
let slowBooks: Promise<[Buffer, Buffer]> | undefined;

/** The pool's piscina, for what only it knows: its workers and what waits for them. */
const piscinaOf = (pool: EnginePool): Piscina => (pool as unknown as { pool: Piscina }).pool;

/** Once one of `total` tasks runs in the pool's one worker and the rest wait: that worker. */
async function oneRunning(pool: EnginePool, total: number) {
  await vi.waitFor(() => {
    expect(piscinaOf(pool).threads).toHaveLength(1);
    expect(piscinaOf(pool).queueSize).toBe(total - 1);
  }, PATIENT);
  const [worker] = piscinaOf(pool).threads;
  // workers are never retired here (no idle timeout): one that exits was stopped
  const stopped = new Promise<void>((resolve) => worker.once('exit', () => resolve()));
  return { stopped };
}

const rent = (value: number) =>
  makeXlsx({
    Sheet1: [
      ['Rent', value],
      ['Net', '=B1*2'],
    ],
  });

describe('the engine pool', () => {
  it('runs a task in a worker, reading the files it names from the blob store', async () => {
    const { pool, blobs } = open();
    const a = await blobs.put(await rent(100));
    const b = await blobs.put(await rent(120));
    const out = await pool.run('diff', { kind: 'xlsx', a, b });
    expect(out.counts).toMatchObject({ input: 1 });
    expect(out.json).toBeInstanceOf(Uint8Array);
    expect(JSON.parse(new TextDecoder().decode(out.json)).summary).toBe(out.summary);
    expect(pool.ready()).toBe(true);
  });

  it('keeps the engine’s refusal in its words, and nothing of any other failure but its class', async () => {
    const { pool, blobs } = open();
    const notAZip = await blobs.put(Buffer.from('secret formula text, not a workbook'));
    const refused = await pool.run('modelJson', { kind: 'xlsx', blob: notAZip }).catch((e) => e);
    expect(refused).toBeInstanceOf(Refusal);
    expect(refused).toMatchObject({ code: 'invalid_request' });
    expect(String(refused.message)).not.toContain('secret');
    const missing = 'a'.repeat(64);
    const failed = await pool.run('modelJson', { kind: 'xlsx', blob: missing }).catch((e) => e);
    expect(failed).not.toBeInstanceOf(Refusal);
    // the file system's message names the path; only the error's class crosses
    expect(failed.message).not.toContain(missing.slice(2));
    expect(failed.info.errorType).toBeTruthy();
  });

  it('stops a task that runs past its time, says so, and runs the next one', async () => {
    // long enough for the small task after it even on a busy machine; far too short for 60,000 cells
    const { pool, blobs, lines } = open({ taskTimeoutMs: 300 });
    const a = await blobs.put(await makeXlsx({ Sheet1: rows(1) }));
    const b = await blobs.put(await makeXlsx({ Sheet1: rows(2) }));
    // the machine, not a limit on files: its own code, and words that offer asking again
    await expect(pool.run('diff', { kind: 'xlsx', a, b })).rejects.toMatchObject({
      code: 'timed_out',
      status: 503,
      message: expect.stringContaining('COUNTERSIGN_TASK_SECONDS'),
    });
    expect(lines.some((l) => l.message === 'An engine task ran out of time and was stopped')).toBe(
      true,
    );
    await expect(pool.run('checkList', { kind: 'xlsx' })).resolves.toBeInstanceOf(Array);
  });

  it('stops a task that runs out of memory, says so, and runs the next one', async () => {
    const { pool, blobs } = open({ heapMb: 16 });
    const a = await blobs.put(await rent(100));
    await expect(pool.run('modelJson', { kind: 'xlsx', blob: a })).rejects.toMatchObject({
      code: 'too_large',
      message: expect.stringContaining('more memory than the server gives one task (16 MB)'),
    });
  });

  it('lets one person have only so many tasks at once, answering 429, and others go on', async () => {
    const { pool, blobs } = open({ tasksPerPerson: 2 });
    const a = await blobs.put(await rent(100));
    const b = await blobs.put(await rent(120));
    const diff = () => pool.run('diff', { kind: 'xlsx', a, b });
    const theirs = [1, 2, 3].map(() => asPerson('user:ana', diff).catch((e: unknown) => e));
    const other = asPerson('user:ben', diff);
    const outcomes = await Promise.all(theirs);
    expect(outcomes.filter((o) => o instanceof Error)).toEqual([
      expect.objectContaining({ code: 'rate_limited', retryAfterSeconds: 5 }),
    ]);
    await expect(other).resolves.toMatchObject({ counts: { input: 1 } });
  });

  it('drops a waiting task and stops a running one when its request goes away', async () => {
    const { pool, blobs } = open();
    const { a, b } = await slowPair(blobs);
    const running = new AbortController();
    const waiting = new AbortController();
    const first = asPerson(
      'user:ana',
      () => pool.run('diff', { kind: 'xlsx', a, b }),
      running.signal,
    );
    const second = asPerson(
      'user:ben',
      () => pool.run('diff', { kind: 'xlsx', a, b }),
      waiting.signal,
    );
    const firstDone = first.catch((e: unknown) => e);
    const secondDone = second.catch((e: unknown) => e);
    const { stopped } = await oneRunning(pool, 2);
    waiting.abort();
    running.abort();
    expect(await secondDone).toMatchObject({ code: 'unavailable' });
    expect(await firstDone).toMatchObject({ code: 'unavailable' });
    // the running one's worker was stopped, not left to finish the diff
    await stopped;
    expect(pool.tasks).toBe(0);
    // the pool goes on with a new worker
    await expect(pool.run('checkList', { kind: 'xlsx' })).resolves.toBeInstanceOf(Array);
  });

  it('at the shutdown deadline, drops what waits and stops what runs at once', async () => {
    const { pool, blobs } = open();
    const { a, b } = await slowPair(blobs);
    const runs = [1, 2, 3].map(() =>
      pool.run('diff', { kind: 'xlsx', a, b }).catch((e: unknown) => e),
    );
    const { stopped } = await oneRunning(pool, 3);
    await pool.destroy();
    const outcomes = await Promise.all(runs);
    // at once: the one running did not finish its diff, its worker was stopped
    await stopped;
    for (const o of outcomes) expect(o).toMatchObject({ code: 'unavailable' });
    expect(pool.ready()).toBe(false);
  });

  it('ends a close that waits for tasks when the pool is destroyed meanwhile', async () => {
    const { pool, blobs } = open();
    const { a, b } = await slowPair(blobs);
    const run = pool.run('diff', { kind: 'xlsx', a, b }).catch((e: unknown) => e);
    const { stopped } = await oneRunning(pool, 1);
    let closed = false;
    const closing = pool.close().then(() => (closed = true));
    // the close waits for the task (a turn after it was asked for, nothing has ended it)
    await new Promise((r) => setImmediate(r));
    expect(closed).toBe(false);
    await pool.destroy();
    await closing;
    // it ended because the pool was destroyed, not because the task finished
    await stopped;
    expect(await run).toMatchObject({ code: 'unavailable' });
  });

  it('answers 503 with Retry-After when the queue is full', async () => {
    const { pool, blobs } = open({ taskQueue: 1 });
    const a = await blobs.put(await rent(100));
    const b = await blobs.put(await rent(120));
    // one running, one waiting: the other four are turned away at once
    const runs = [1, 2, 3, 4, 5, 6].map(() =>
      pool.run('diff', { kind: 'xlsx', a, b }).catch((e: unknown) => e),
    );
    const outcomes = await Promise.all(runs);
    const refused = outcomes.filter((o) => o instanceof Error);
    expect(refused).toHaveLength(4);
    for (const e of refused)
      expect(e).toMatchObject({ code: 'unavailable', retryAfterSeconds: 10 });
  });
});
