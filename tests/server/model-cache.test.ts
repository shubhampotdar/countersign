/**
 * The workflow's cache of parsed files and computed results: one parse per
 * stored file, shared by concurrent callers, and no cached failures.
 */
import { createHash } from 'node:crypto';
import { describe, expect, it } from 'vitest';
import type { StorageAdapter } from '../../src/server/storage/StorageAdapter';
import { ModelCache } from '../../src/server/workflow/model-cache';
import { makeXlsx, type Spec } from '../helpers';

/** In-memory blob store that counts reads. */
class CountingStorage implements StorageAdapter {
  readonly name = 'memory';
  reads = 0;
  private readonly blobs = new Map<string, Buffer>();

  async put(data: Buffer): Promise<string> {
    const hash = createHash('sha256').update(data).digest('hex');
    this.blobs.set(hash, data);
    return hash;
  }

  async get(hash: string): Promise<Buffer> {
    this.reads++;
    const data = this.blobs.get(hash);
    if (!data) throw new Error(`No blob ${hash}`);
    return data;
  }

  async has(hash: string): Promise<boolean> {
    return this.blobs.has(hash);
  }

  async size(hash: string): Promise<number> {
    return (await this.get(hash)).length;
  }
}

/** A three-line model whose rent is the only input that changes. */
function smallModel(rent: number): Spec[string] {
  return [
    ['Item', 'Value'],
    ['Rent', rent],
    ['Vacancy', 0.05],
    ['Net', '=B2*(1-B3)'],
  ];
}

describe('model cache', () => {
  it('parses a stored file once, even when two requests ask for it at the same time', async () => {
    const storage = new CountingStorage();
    const blob = await storage.put(await makeXlsx({ Sheet1: [['Rent', 100]] }));
    const cache = new ModelCache(storage);
    const [a, b] = await Promise.all([cache.get('xlsx', blob), cache.get('xlsx', blob)]);
    expect(a).toBe(b);
    expect(await cache.get('xlsx', blob)).toBe(a);
    expect(storage.reads).toBe(1);
  });

  it('does not keep a failed parse, so the next request tries again', async () => {
    const storage = new CountingStorage();
    const blob = await storage.put(Buffer.from('not a workbook'));
    const cache = new ModelCache(storage);
    await expect(cache.get('xlsx', blob)).rejects.toThrow();
    await expect(cache.get('xlsx', blob)).rejects.toThrow();
    expect(storage.reads).toBe(2);
  });

  it('reuses a computed result for the same key', () => {
    const cache = new ModelCache(new CountingStorage());
    let runs = 0;
    const compute = (): number => ++runs;
    expect(cache.memoize('k', compute)).toBe(1);
    expect(cache.memoize('k', compute)).toBe(1);
    expect(cache.memoize('other', compute)).toBe(2);
  });

  it('keeps only successful async results', async () => {
    const cache = new ModelCache(new CountingStorage());
    let attempts = 0;
    const flaky = async (): Promise<string> => {
      attempts++;
      if (attempts === 1) throw new Error('first attempt fails');
      return 'written';
    };
    await expect(cache.memoizeResult('write', flaky)).rejects.toThrow('first attempt fails');
    expect(await cache.memoizeResult('write', flaky)).toBe('written');
    expect(await cache.memoizeResult('write', flaky)).toBe('written');
    expect(attempts).toBe(2);
  });

  it('caches the diff of two models by identity', async () => {
    const storage = new CountingStorage();
    const cache = new ModelCache(storage);
    const load = async (rent: number) =>
      cache.get('xlsx', await storage.put(await makeXlsx({ Sheet1: smallModel(rent) })));
    const before = await load(100);
    const after = await load(120);
    const diff = cache.workbookDiff(before, after);
    expect(diff.counts.input).toBe(1);
    expect(cache.workbookDiff(before, after)).toBe(diff);
  });
});
