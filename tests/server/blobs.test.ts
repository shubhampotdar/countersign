/** File contents are stored once under the SHA-256 of their bytes, and only a hash can name one. */
import { createHash } from 'node:crypto';
import { mkdtempSync, readdirSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { DiskBlobStore } from '../../src/server/blobs/disk-blob-store';

const roots: string[] = [];
afterEach(() => {
  for (const root of roots.splice(0)) rmSync(root, { recursive: true, force: true });
});

function store(): { blobs: DiskBlobStore; root: string } {
  const root = mkdtempSync(path.join(tmpdir(), 'countersign-blobs-'));
  roots.push(root);
  return { blobs: new DiskBlobStore(root), root };
}

describe('the blob store', () => {
  it('stores bytes under their SHA-256, once', async () => {
    const { blobs, root } = store();
    const bytes = Buffer.from('a workbook');
    const hash = await blobs.put(bytes);
    expect(hash).toBe(createHash('sha256').update(bytes).digest('hex'));
    expect(await blobs.put(bytes)).toBe(hash);
    expect(readdirSync(path.join(root, hash.slice(0, 2)))).toEqual([hash.slice(2)]);
    expect(await blobs.get(hash)).toEqual(bytes);
    expect(await blobs.has(hash)).toBe(true);
    expect(await blobs.has('0'.repeat(64))).toBe(false);
  });

  it('refuses a name that is not a hash, so no path can leave the folder', async () => {
    const { blobs } = store();
    await expect(blobs.get('../../etc/passwd')).rejects.toThrow('Invalid content hash');
    expect(await blobs.has('../x')).toBe(false);
  });
});
