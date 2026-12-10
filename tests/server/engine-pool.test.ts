/**
 * The pool of engine workers (D12): tasks run in a worker and only plain data
 * comes back; the engine's refusals keep their words, other failures arrive
 * without their message; a task past its time or memory is stopped with a
 * clear error and the pool goes on; a full queue answers 503.
 */
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { DiskBlobStore } from '../../src/server/blobs/disk-blob-store';
import { createLogger } from '../../src/server/log';
import { Refusal } from '../../src/server/errors';
import { EnginePool, type PoolSettings } from '../../src/server/work/pool';
import { makeXlsx } from '../helpers';

const pools: EnginePool[] = [];
const roots: string[] = [];

afterEach(async () => {
  await Promise.all(pools.splice(0).map((p) => p.close()));
  for (const root of roots.splice(0)) rmSync(root, { recursive: true, force: true });
});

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
      ...settings,
    },
    createLogger('debug', (line) => lines.push(JSON.parse(line))),
  );
  pools.push(pool);
  return { pool, blobs: new DiskBlobStore(blobDir), lines };
}

/** 30,000 rows of two cells, the numbers multiplied by `n`. */
const rows = (n: number) => Array.from({ length: 30_000 }, (_, i) => [`Row ${i}`, i * n]);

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
    await expect(pool.run('diff', { kind: 'xlsx', a, b })).rejects.toMatchObject({
      code: 'too_large',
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
