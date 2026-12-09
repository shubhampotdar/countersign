/**
 * Blobs as files on local disk, under the first two hex digits of their hash
 * so no folder grows too large: <root>/ab/cdef0123...
 */
import { createHash, randomBytes } from 'node:crypto';
import { mkdir, readFile, rename, stat, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { BLOB_HASH, type BlobStore } from './blob-store';

export class DiskBlobStore implements BlobStore {
  constructor(private readonly root: string) {}

  private pathFor(hash: string): string {
    // the hash names a file, so anything else could reach outside the folder
    if (!BLOB_HASH.test(hash)) throw new Error('Invalid content hash');
    return path.join(this.root, hash.slice(0, 2), hash.slice(2));
  }

  async put(data: Buffer): Promise<string> {
    const hash = createHash('sha256').update(data).digest('hex');
    if (await this.has(hash)) return hash;
    const target = this.pathFor(hash);
    await mkdir(path.dirname(target), { recursive: true });
    // written beside the target and renamed, so a reader never sees half a file
    const temporary = `${target}.${randomBytes(6).toString('hex')}.tmp`;
    await writeFile(temporary, data);
    await rename(temporary, target);
    return hash;
  }

  async get(hash: string): Promise<Buffer> {
    return readFile(this.pathFor(hash));
  }

  async has(hash: string): Promise<boolean> {
    if (!BLOB_HASH.test(hash)) return false;
    try {
      await stat(this.pathFor(hash));
      return true;
    } catch {
      return false;
    }
  }
}
