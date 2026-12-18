/**
 * The pool of engine workers (D12): tasks run in a worker and only plain data
 * comes back; the engine's refusals keep their words, other failures arrive
 * without their message; a task past its time or memory is stopped with a
 * clear error and the pool goes on; a full queue answers 503.
 */
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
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

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PART = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

/**
 * A workbook of `length` rows of two cells (30,000 by default), the numbers multiplied by `n`:
 * big enough to keep a worker busy for seconds, written as its XML and stored unzipped, so
 * making it takes milliseconds (a workbook library takes seconds, tens on a busy machine,
 * which a test would spend before it starts).
 */
async function bigBook(n: number, length = 30_000): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${PART}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${PART}.worksheet+xml"/></Types>`,
  );
  zip.file(
    '_rels/.rels',
    `${XML}<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${DOC}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  );
  zip.file(
    'xl/workbook.xml',
    `${XML}<workbook xmlns="${MAIN}" xmlns:r="${DOC}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  );
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `${XML}<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${DOC}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
  );
  const rows = Array.from(
    { length },
    (_, i) =>
      `<row r="${i + 1}"><c r="A${i + 1}" t="inlineStr"><is><t>Row ${i}</t></is></c><c r="B${i + 1}"><v>${i * n}</v></c></row>`,
  );
  zip.file(
    'xl/worksheets/sheet1.xml',
    `${XML}<worksheet xmlns="${MAIN}"><sheetData>${rows.join('')}</sheetData></worksheet>`,
  );
  return zip.generateAsync({ type: 'nodebuffer', compression: 'STORE' });
}

/** Work done for a request by `person`, cancelled when `signal` fires. */
const asPerson = <T>(person: string, fn: () => Promise<T>, signal = new AbortController().signal) =>
  asRequest({ person: () => person, signal }, fn);

/** Work done for a request by `person` in `workspace` (the route's permission found it). */
const asIn = <T>(person: string, workspace: string, fn: () => Promise<T>) =>
  asRequest({ person: () => person, workspace, signal: new AbortController().signal }, fn);

/** As a request the API named `line`, the person responsible, and `group`, whose turn it takes. */
const asOwner = <T>(line: string, group: string, fn: () => Promise<T>) =>
  asRequest({ person: () => line, line, group, signal: new AbortController().signal }, fn);

/** As a request from the account `person`, whose turn and group the API worked out as `line` and `group`. */
const asAccount = <T>(person: string, line: string, group: string, fn: () => Promise<T>) =>
  asRequest({ person: () => person, line, group, signal: new AbortController().signal }, fn);

/** Two workbooks whose diff keeps a worker busy for seconds (tens on a busy machine). */
async function slowPair(blobs: DiskBlobStore) {
  const [first, second] = await Promise.all([bigBook(1, 120_000), bigBook(2, 120_000)]);
  return { a: await blobs.put(first), b: await blobs.put(second) };
}

/**
 * Two workbooks as slow to read as `slowPair`'s whose diff is one row added: many of them finished
 * at once hold little memory.
 */
async function slowQuietPair(blobs: DiskBlobStore) {
  const [first, second] = await Promise.all([bigBook(1, 120_000), bigBook(1, 120_001)]);
  return { a: await blobs.put(first), b: await blobs.put(second) };
}

/** Of two visitors' big comparisons in one workspace, how many wait once both are asked for. */
async function waitingOfTwoIn(demo: boolean): Promise<number> {
  const { pool, blobs } = open({ workers: 2, demo });
  const { a, b } = await slowPair(blobs);
  const runs = ['address:1', 'address:2'].map((who) =>
    asIn(who, '1', () => pool.run('diff', { kind: 'xlsx', a, b })).catch((e: unknown) => e),
  );
  // both started, or one waiting for the workspace’s turn
  await vi.waitFor(() => expect(pool.tasks).toBe(2), PATIENT);
  await new Promise((r) => setTimeout(r, 50));
  const waiting = pool.waiting;
  await pool.destroy();
  await Promise.all(runs);
  return waiting;
}

/** The pool's piscina, for what only it knows: its workers and what waits for them. */
const piscinaOf = (pool: EnginePool): Piscina => (pool as unknown as { pool: Piscina }).pool;

/** Once one of `total` tasks runs in the pool's one worker and the rest wait: that worker. */
async function oneRunning(pool: EnginePool, total: number) {
  await vi.waitFor(() => {
    expect(piscinaOf(pool).threads).toHaveLength(1);
    // the rest wait in the pool's own lines, piscina given only what a worker runs
    expect(pool.waiting).toBe(total - 1);
    expect(piscinaOf(pool).queueSize).toBe(0);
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
    const a = await blobs.put(await bigBook(1));
    const b = await blobs.put(await bigBook(2));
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

  it('tells whoever asked how many files a worker had to parse for them', async () => {
    const { pool, blobs } = open();
    const a = await blobs.put(await rent(100));
    const b = await blobs.put(await rent(120));
    const charged: number[] = [];
    const ask = () =>
      asRequest(
        {
          person: () => 'user:ana',
          signal: new AbortController().signal,
          chargeParses: (n) => charged.push(n),
        },
        () => pool.run('diff', { kind: 'xlsx', a, b }),
      );
    await ask();
    // the second time the worker has both: nothing parsed, nothing charged
    await ask();
    expect(charged).toEqual([2]);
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
      expect.objectContaining({ code: 'rate_limited', retryAfterSeconds: 2 }),
    ]);
    await expect(other).resolves.toMatchObject({ counts: { input: 1 } });
  });

  it('starts another person’s task at once while one person floods two workers', async () => {
    const { pool, blobs } = open({ workers: 2, tasksPerPerson: 4 });
    const { a, b } = await slowPair(blobs);
    const small = [await blobs.put(await rent(100)), await blobs.put(await rent(120))];
    const flood = [1, 2, 3, 4].map(() =>
      asPerson('user:ana', () => pool.run('diff', { kind: 'xlsx', a, b })).catch((e: unknown) => e),
    );
    // one of hers runs, three wait in her line: a worker stays free for anyone else
    await vi.waitFor(() => expect(pool.waiting).toBe(3), PATIENT);
    const asked = performance.now();
    await expect(
      asPerson('user:ben', () => pool.run('diff', { kind: 'xlsx', a: small[0], b: small[1] })),
    ).resolves.toMatchObject({ counts: { input: 1 } });
    const took = performance.now() - asked;
    // his small diff did not wait for her big ones (each takes seconds)
    const first = await Promise.race(flood.map((p) => p.then(() => performance.now())));
    expect(first - asked).toBeGreaterThan(took);
    await pool.destroy();
    await Promise.all(flood);
  });

  it('serves people in turn when one worker is shared', async () => {
    const { pool, blobs } = open({ workers: 1, tasksPerPerson: 4 });
    const { a, b } = await slowPair(blobs);
    const small = [await blobs.put(await rent(100)), await blobs.put(await rent(120))];
    const order: string[] = [];
    const run = (person: string, big: boolean) =>
      asPerson(person, () =>
        pool.run('diff', big ? { kind: 'xlsx', a, b } : { kind: 'xlsx', a: small[0], b: small[1] }),
      ).then(() => order.push(person));
    // she asks for three first, then he asks for one: his comes second, not fourth
    const hers = [run('user:ana', true), run('user:ana', false), run('user:ana', false)];
    await vi.waitFor(() => expect(pool.waiting).toBe(2), PATIENT);
    const his = run('user:ben', false);
    await Promise.all([...hers, his]);
    expect(order).toEqual(['user:ana', 'user:ben', 'user:ana', 'user:ana']);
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

  it('serves every one of a team one person invited on an idle server, each asking for one (p96)', async () => {
    const { pool, blobs } = open({ workers: 2, taskQueue: 6, tasksPerPerson: 4 });
    const a = await blobs.put(await rent(100));
    const b = await blobs.put(await rent(120));
    // the lead and five colleagues they invited, in a workspace the lead made: one turn, one group
    const team = ['lead', 'c0', 'c1', 'c2', 'c3', 'c4'];
    const outcomes = await Promise.all(
      team.map((who) =>
        asAccount(`user:${who}`, 'r:lead', 'r:lead', () =>
          pool.run('diff', { kind: 'xlsx', a, b }),
        ).catch((e: unknown) => e),
      ),
    );
    expect(outcomes.filter((o) => o instanceof Error)).toEqual([]);
    // the cap is each account's own: one of them asking for five has one refused
    const { a: x, b: y } = await slowQuietPair(blobs);
    const five = Array.from({ length: 5 }, () =>
      asAccount('user:c0', 'r:lead', 'r:lead', () =>
        pool.run('diff', { kind: 'xlsx', a: x, b: y }),
      ).catch((e: unknown) => e),
    );
    await expect(Promise.race(five)).resolves.toMatchObject({
      code: 'rate_limited',
      message: expect.stringContaining('You already have'),
    });
    await pool.destroy();
    await Promise.all(five);
  });

  it('lets no group hold more than the queue’s size, even alone: the other half is for others', async () => {
    // one worker and three places waiting: four fill it, and one workspace's people hold no more
    const { pool, blobs } = open({ taskQueue: 3, tasksPerPerson: 100 });
    const { a, b } = await slowQuietPair(blobs);
    const small = [await blobs.put(await rent(100)), await blobs.put(await rent(120))];
    const slow = (n: number) =>
      asAccount(`user:p${n}`, 'r:lead', 'w:1', () =>
        pool.run('diff', { kind: 'xlsx', a, b }),
      ).catch((e: unknown) => e);
    const held = Array.from({ length: 4 }, (_, n) => slow(n));
    await vi.waitFor(() => expect(pool.tasks).toBe(4), PATIENT);
    // alone on the server, the fifth is its own to wait for, never the server's
    await expect(slow(4)).resolves.toMatchObject({
      code: 'rate_limited',
      retryAfterSeconds: 10,
      message: expect.stringContaining('in this workspace'),
    });
    // nor does the person responsible get more through another workspace of theirs
    await expect(
      asAccount('user:p9', 'r:lead', 'w:2', () => pool.run('diff', { kind: 'xlsx', a, b })),
    ).rejects.toMatchObject({ code: 'rate_limited' });
    // and another workspace gets all three it asks for
    const quick = () =>
      asAccount('user:bob', 'r:bob', 'w:7', () =>
        pool.run('diff', { kind: 'xlsx', a: small[0], b: small[1] }),
      ).catch((e: unknown) => e);
    const bob = [quick(), quick(), quick()];
    await vi.waitFor(() => expect(pool.tasks).toBe(7), PATIENT);
    await pool.destroy();
    await Promise.all([...held, ...bob]);
  });

  it('serves another workspace whole while one member’s invited team floods (p101)', async () => {
    // two workers and six places waiting: eight in all; four accounts of one team ask four each
    const { pool, blobs } = open({ workers: 2, taskQueue: 6, tasksPerPerson: 4 });
    const { a, b } = await slowQuietPair(blobs);
    const small = [await blobs.put(await rent(100)), await blobs.put(await rent(120))];
    const team = ['lead', 'alt1', 'alt2', 'alt3'].flatMap((who) =>
      Array.from({ length: 4 }, () =>
        asAccount(`user:${who}`, 'r:lead', 'r:lead', () =>
          pool.run('diff', { kind: 'xlsx', a, b }),
        ).catch((e: unknown) => e),
      ),
    );
    // the team holds the queue's size, no more: eight in, the other eight refused as its own
    await vi.waitFor(() => expect(pool.tasks).toBe(8), PATIENT);
    const refused = (await Promise.race([
      Promise.all(team.slice(8)),
      new Promise((r) => setTimeout(r, 50, [])),
    ])) as unknown[];
    expect(
      refused.length === 0 ||
        refused.every((x) => (x as { code?: string }).code === 'rate_limited'),
    ).toBe(true);
    // Bob, in a workspace an administrator made, gets all three he asks for
    const bob = Array.from({ length: 3 }, () =>
      asAccount('user:bob', 'r:bob', 'w:2', () =>
        pool.run('diff', { kind: 'xlsx', a: small[0], b: small[1] }),
      ).catch((e: unknown) => e),
    );
    await vi.waitFor(() => expect(pool.tasks).toBe(11), PATIENT);
    // and the team asking again while he is in is refused, as its own
    await expect(
      asAccount('user:alt1', 'r:lead', 'r:lead', () => pool.run('diff', { kind: 'xlsx', a, b })),
    ).rejects.toMatchObject({ code: 'rate_limited' });
    await pool.destroy();
    const outcomes = await Promise.all([...team, ...bob]);
    expect(
      outcomes
        .slice(16)
        .filter(
          (o) =>
            (o as { code?: string }).code === 'rate_limited' ||
            (o as { code?: string }).code === 'unavailable',
        ),
    ).toEqual([]);
  });

  it('refuses whoever fills a full queue with 429, and always lets in a group or a person with nothing in', async () => {
    // one worker and three places waiting: four tasks fill it
    const { pool, blobs } = open({ taskQueue: 3, tasksPerPerson: 100 });
    const { a, b } = await slowQuietPair(blobs);
    const small = [await blobs.put(await rent(100)), await blobs.put(await rent(120))];
    const slow = () => pool.run('diff', { kind: 'xlsx', a, b }).catch((e: unknown) => e);
    const quick = () =>
      pool.run('diff', { kind: 'xlsx', a: small[0], b: small[1] }).catch((e: unknown) => e);
    // another workspace has one in; one workspace fills the rest: what it asks for next is
    // refused, its own fault, with a time to wait
    const filling = [
      asIn('user:zed', '9', slow),
      ...[1, 2, 3].map(() => asIn('user:ana', '1', slow)),
    ];
    await vi.waitFor(() => expect(pool.tasks).toBe(4), PATIENT);
    await expect(asIn('user:ana', '1', slow)).resolves.toMatchObject({
      code: 'rate_limited',
      retryAfterSeconds: 10,
      message: expect.stringContaining('in this workspace'),
    });
    // another member of it with nothing in gets one in, and no more
    const others = [asIn('user:bo', '1', quick)];
    await expect(asIn('user:bo', '1', quick)).resolves.toMatchObject({ code: 'rate_limited' });
    // another workspace gets in, up to its share (half, with two holding it)
    others.push(asIn('user:cy', '2', quick), asIn('user:cy', '2', quick));
    await expect(asIn('user:cy', '2', quick)).resolves.toMatchObject({ code: 'rate_limited' });
    // past twice the queue's size, a workspace with nothing in still gets in
    others.push(asIn('user:dee', '3', quick), asIn('user:eve', '4', quick));
    await vi.waitFor(() => expect(pool.tasks).toBe(9), PATIENT);
    others.push(asIn('user:fay', '5', quick));
    await vi.waitFor(() => expect(pool.tasks).toBe(10), PATIENT);
    // and so does the server's own work, with none in
    others.push(quick());
    await vi.waitFor(() => expect(pool.tasks).toBe(11), PATIENT);
    await pool.destroy();
    await Promise.all([...filling, ...others]);
  });

  it('refuses everyone past four times the queue’s size, newcomers too', async () => {
    // one worker and one place waiting: two tasks fill it, eight newcomers are the most let in
    const { pool, blobs } = open({ taskQueue: 1, tasksPerPerson: 100 });
    const { a, b } = await slowQuietPair(blobs);
    const slow = (n: number) =>
      asIn(`user:n${n}`, String(n), () => pool.run('diff', { kind: 'xlsx', a, b })).catch(
        (e: unknown) => e,
      );
    const held = Array.from({ length: 8 }, (_, n) => slow(n));
    await vi.waitFor(() => expect(pool.tasks).toBe(8), PATIENT);
    await expect(slow(8)).resolves.toMatchObject({ code: 'unavailable', retryAfterSeconds: 10 });
    await pool.destroy();
    await Promise.all(held);
  });

  it('lets everyone at one address in the demo have twice one person’s at once, together', async () => {
    const { pool, blobs } = open({ taskQueue: 64, tasksPerPerson: 2 });
    const { a, b } = await slowQuietPair(blobs);
    const slow = (line: string) =>
      asOwner(line, 'a:203.0.113.9', () => pool.run('diff', { kind: 'xlsx', a, b })).catch(
        (e: unknown) => e,
      );
    // three sample people at one address: two each would be six, the address has four
    const held = ['ana', 'ana', 'ben', 'ben'].map((who) => slow(`203.0.113.9 as user:${who}`));
    await vi.waitFor(() => expect(pool.tasks).toBe(4), PATIENT);
    await expect(slow('203.0.113.9 as user:cy')).resolves.toMatchObject({
      code: 'rate_limited',
      message: expect.stringContaining('network address'),
    });
    // another address is not held up by it
    const other = asOwner('198.51.100.4', 'a:198.51.100.4', () =>
      pool.run('diff', { kind: 'xlsx', a, b }).catch((e: unknown) => e),
    );
    await vi.waitFor(() => expect(pool.tasks).toBe(5), PATIENT);
    await pool.destroy();
    await Promise.all([...held, other]);
  });

  it('counts accounts and workspaces one person made as that person’s, so a newcomer still gets in (p91)', async () => {
    // one worker and three places waiting: four tasks fill it
    const { pool, blobs } = open({ taskQueue: 3, tasksPerPerson: 100 });
    const { a, b } = await slowQuietPair(blobs);
    const small = [await blobs.put(await rent(100)), await blobs.put(await rent(120))];
    const slow = () => pool.run('diff', { kind: 'xlsx', a, b }).catch((e: unknown) => e);
    const quick = () =>
      pool.run('diff', { kind: 'xlsx', a: small[0], b: small[1] }).catch((e: unknown) => e);
    // an honest workspace has one in
    const honest = [asOwner('r:bob', 'w:10', slow)];
    // four accounts one member invited, each into four workspaces of its own: sixteen asks, all
    // that member's, who is let in up to the queue's size and then to their share alone
    const refusals: unknown[] = [];
    const flood = Array.from({ length: 16 }, () =>
      asOwner('r:mal', 'r:mal', slow).then((x) => {
        refusals.push(x);
        return x;
      }),
    );
    // let in up to the queue's size, the rest refused: three hold places, thirteen are answered
    await vi.waitFor(() => expect(refusals).toHaveLength(13), PATIENT);
    expect(pool.tasks).toBe(4);
    expect(refusals.every((x) => (x as { code?: string }).code === 'rate_limited')).toBe(true);
    // a newcomer from a root of their own, idle, gets in; the honest workspace gets a second
    const cat = asOwner('r:cat', 'w:11', quick);
    const second = asOwner('r:bob', 'w:10', quick);
    await vi.waitFor(() => expect(pool.tasks).toBe(6), PATIENT);
    await pool.destroy();
    await Promise.all([...honest, ...flood, cat, second]);
  });

  it('shares the workers between workspaces first: accounts made in one cannot hold up another, nor the server’s own work', async () => {
    const { pool, blobs } = open({ workers: 2, tasksPerPerson: 4, taskQueue: 64 });
    const { a, b } = await slowQuietPair(blobs);
    const small = [await blobs.put(await rent(100)), await blobs.put(await rent(120))];
    // six accounts of one member’s workspace, four big comparisons each: one runs, the rest wait
    const flood = ['a', 'b', 'c', 'd', 'e', 'f'].flatMap((who) =>
      [1, 2, 3, 4].map(() =>
        asIn(`user:${who}`, '1', () => pool.run('diff', { kind: 'xlsx', a, b })).catch(
          (e: unknown) => e,
        ),
      ),
    );
    await vi.waitFor(() => expect(pool.waiting).toBe(23), PATIENT);
    const asked = performance.now();
    const quick = { kind: 'xlsx' as const, a: small[0], b: small[1] };
    // another workspace’s comparison, and the server’s own work (no person), start on the worker
    // the flood leaves free
    const [theirs, server] = await Promise.all([
      asIn('user:zed', '2', () => pool.run('diff', quick)).then(() => performance.now()),
      pool.run('diff', quick).then(() => performance.now()),
    ]);
    const first = await Promise.race(flood.map((p) => p.then(() => performance.now())));
    expect(first).toBeGreaterThan(Math.max(theirs, server));
    expect(Math.max(theirs, server) - asked).toBeLessThan(first - asked);
    await pool.destroy();
    await Promise.all(flood);
  });

  it('in the demo, whose visitors share its workspaces, shares the workers between visitors', async () => {
    // two visitors in the demo’s workspace each run at once: the workspace is not one turn there
    expect(await waitingOfTwoIn(true)).toBe(0);
    // outside the demo, the same two in one workspace take its one turn in turn
    expect(await waitingOfTwoIn(false)).toBe(1);
  });
});
