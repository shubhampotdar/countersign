/**
 * What a search's folding costs (ModelStore.folded): each cell folded only as far as is kept, a
 * sheet too large refused before any folding, the fold held in the model cache under its budget,
 * and every task charged to whoever asked whatever its outcome.
 */
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import type { SheetModel } from '../../src/engine/xlsx/types';
import { DiskBlobStore } from '../../src/server/blobs/disk-blob-store';
import { createLogger } from '../../src/server/log';
import { EnginePool } from '../../src/server/work/pool';
import { asRequest } from '../../src/server/work/request-context';
import {
  FIND_SHEET_MOST,
  FOLDED_MOST_PER_CHARACTER,
  FOLDED_PER_SEARCH,
  foldCapped,
  ModelStore,
} from '../../src/server/work/tasks/context';
import { foldForFind } from '../../src/shared/api/versions';
import { makeXlsx } from '../helpers';
import { PATIENT_TEST_MS } from './harness';

const roots: string[] = [];
const pools: EnginePool[] = [];

afterEach(async () => {
  await Promise.all(pools.splice(0).map((p) => p.close()));
  for (const root of roots.splice(0)) rmSync(root, { recursive: true, force: true });
}, PATIENT_TEST_MS);

function folder(): string {
  const root = mkdtempSync(path.join(tmpdir(), 'countersign-fold-'));
  roots.push(root);
  return root;
}

/** A model store with `budget` bytes of cache. */
function store(budget = 256 * 1024 * 1024): ModelStore {
  return new ModelStore(new DiskBlobStore(folder()), { ...DEFAULT_LIMITS }, budget);
}

/** The bytes a store's cache holds. */
const held = (models: ModelStore) =>
  (models as unknown as { cache: { bytes: number } }).cache.bytes;

/** A sheet of `rows` cells, each `text` and its row number. */
function sheetOf(rows: number, text: string): SheetModel {
  const cells: SheetModel['cells'] = {};
  for (let r = 1; r <= rows; r++) cells[`${r}:1`] = { r, c: 1, value: `${text}${r}` };
  return { name: 'S', rowCount: rows, colCount: 1, cells } as SheetModel;
}

/** A probe's cell: as long as Excel lets a cell be, of a character that folds to eighteen. */
const LONG = 'ﷺ'.repeat(32_767);

/** A repeatable stream of numbers from `seed`. */
function random(seed: number): () => number {
  let x = seed;
  return () => {
    x = (x * 1_103_515_245 + 12_345) % 2_147_483_648;
    return x / 2_147_483_648;
  };
}

describe('folding a cell', () => {
  it('in pieces gives the fold of the whole, cut where it is kept', () => {
    // letters whose folding looks at their neighbours, or makes many, or is two halves
    const letters = ['Σ', 'σ', 'ς', 'Α', ' ', 'ﷺ', '😀', 'é', 'İ', 'ß', 'ẞ', '한', 'ﬁ', 'a', '.'];
    const next = random(7);
    for (let i = 0; i < 200; i++) {
      let text = '';
      while (text.length < 3000) text += letters[Math.floor(next() * letters.length)];
      expect(foldCapped(text, Infinity), `text ${i}`).toBe(foldForFind(text));
      const most = FOLDED_MOST_PER_CHARACTER * text.length;
      expect(foldCapped(text, most), `text ${i}, cut`).toBe(foldForFind(text).slice(0, most));
    }
  });

  it('folds a text that grows no further than is kept', () => {
    const most = FOLDED_MOST_PER_CHARACTER * LONG.length;
    const started = performance.now();
    const kept = foldCapped(LONG, most);
    const capped = performance.now() - started;
    expect(kept).toBe(foldForFind(LONG).slice(0, most));
    // folding it whole makes nine times as much
    const again = performance.now();
    foldForFind(LONG);
    expect(capped).toBeLessThan(performance.now() - again);
  });
});

describe('folding a sheet', () => {
  it('refuses one too large to search before folding anything (p85, 700 such cells)', async () => {
    const models = store();
    const started = performance.now();
    await expect(models.folded(sheetOf(700, LONG))).rejects.toMatchObject({
      info: { code: 'too_large', message: expect.stringContaining('too large to search') },
    });
    expect(performance.now() - started).toBeLessThan(1000);
    expect(models.folds).toBe(0);
    expect(700 * LONG.length).toBeGreaterThan(FIND_SHEET_MOST);
  });

  it(
    'folds one within the cap only as far as is kept, held and counted in the cache (p85, 300)',
    async () => {
      // what folding thirty such cells whole takes, and folding the sheet's 300 as the store does,
      // each the quickest of three taken in turn: a machine busy for a moment slows one try of
      // each, not the comparison
      let thirtyWhole = Infinity;
      let sheet = Infinity;
      let models = store();
      let cells: Awaited<ReturnType<typeof models.folded>> = [];
      for (let i = 0; i < 3; i++) {
        let at = performance.now();
        for (let n = 0; n < 30; n++) foldForFind(LONG);
        thirtyWhole = Math.min(thirtyWhole, performance.now() - at);
        models = store();
        at = performance.now();
        cells = await models.folded(sheetOf(300, LONG));
        sheet = Math.min(sheet, performance.now() - at);
      }
      // each cell folded as far as is kept, a ninth of it: no more than a hundred folded whole,
      // where folding all 300 whole takes three times that
      expect(sheet).toBeLessThan((100 / 30) * thirtyWhole);
      expect(cells).toHaveLength(300);
      const most = FOLDED_MOST_PER_CHARACTER * (LONG.length + 1);
      expect(cells[0].value).toBe(foldForFind(`${LONG}1`).slice(0, most));
      expect(cells.every((cell) => cell.value.length <= FOLDED_MOST_PER_CHARACTER * 32_770)).toBe(
        true,
      );
      // charged as searches, for the characters kept
      const kept = cells.reduce((n, cell) => n + cell.value.length, 0);
      expect(models.folds).toBe(Math.floor(kept / FOLDED_PER_SEARCH));
      expect(models.folds).toBeGreaterThan(0);
      // the cache counts what it holds
      expect(held(models)).toBeGreaterThanOrEqual(2 * kept);
    },
    PATIENT_TEST_MS,
  );

  it(
    'keeps no fold larger than the cache, so none is left over to crowd out later work',
    async () => {
      const models = store(4 * 1024 * 1024);
      const sheet = sheetOf(100, LONG);
      await models.folded(sheet);
      const once = models.folds;
      expect(once).toBeGreaterThan(0);
      expect(held(models)).toBeLessThanOrEqual(4 * 1024 * 1024);
      // not kept: a second search folds it again, and pays again
      await models.folded(sheet);
      expect(models.folds).toBe(2 * once);
    },
    PATIENT_TEST_MS,
  );

  it('folds a sheet once while it is kept', async () => {
    const models = store();
    const sheet = sheetOf(50, LONG);
    const first = await models.folded(sheet);
    const folds = models.folds;
    expect(await models.folded(sheet)).toBe(first);
    expect(models.folds).toBe(folds);
  });
});

/** A pool of one worker with `heapMb` of heap, and its blob store. */
function pool(heapMb: number): { run: EnginePool; blobs: DiskBlobStore } {
  const blobDir = path.join(folder(), 'blobs');
  const run = new EnginePool(
    {
      blobDir,
      limits: { ...DEFAULT_LIMITS },
      modelCacheBytes: 64 * 1024 * 1024,
      demo: false,
      workers: 1,
      heapMb,
      taskTimeoutMs: 60_000,
      taskQueue: 8,
      tasksPerPerson: 4,
    },
    createLogger('error', () => {}),
  );
  pools.push(run);
  return { run, blobs: new DiskBlobStore(blobDir) };
}

/** Run `fn` as ana, the files charged to her pushed onto `charged`. */
const asAna = <T>(charged: number[], fn: () => Promise<T>) =>
  asRequest(
    {
      person: () => 'user:ana',
      signal: new AbortController().signal,
      chargeParses: (n) => charged.push(n),
    },
    fn,
  );

describe('a task’s charge', () => {
  it(
    'is made when the task is refused, and when its worker runs out of memory',
    async () => {
      const charged: number[] = [];
      const { run, blobs } = pool(1536);
      const broken = await blobs.put(Buffer.from('not a workbook at all'));
      await expect(
        asAna(charged, () => run.run('modelJson', { kind: 'xlsx', blob: broken })),
      ).rejects.toBeTruthy();
      // the file it read and could not make sense of
      expect(charged).toEqual([1]);
      const small = pool(16);
      const rows = Array.from({ length: 100 }, (_, i) => [`Rent ${i}`, i]);
      const book = await small.blobs.put(await makeXlsx({ S: rows }));
      await expect(
        asAna(charged, () => small.run.run('modelJson', { kind: 'xlsx', blob: book })),
      ).rejects.toMatchObject({ code: 'too_large' });
      // what it read is not said: counted as reading both its files
      expect(charged).toEqual([1, 2]);
    },
    PATIENT_TEST_MS,
  );
});
