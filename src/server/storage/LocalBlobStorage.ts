import { createHash } from 'node:crypto';
import { mkdir, readFile, stat, writeFile, rename } from 'node:fs/promises';
import path from 'node:path';
import type { StorageAdapter } from './StorageAdapter';

/** Content-addressed blob store on local disk: <root>/ab/cdef0123... */
export class LocalBlobStorage implements StorageAdapter {
  readonly name = 'Local disk';
  constructor(private readonly root: string) {}

  private pathFor(hash: string) {
    if (!/^[a-f0-9]{64}$/.test(hash)) throw new Error('Invalid content hash');
    return path.join(this.root, hash.slice(0, 2), hash.slice(2));
  }

  async put(data: Buffer): Promise<string> {
    const hash = createHash('sha256').update(data).digest('hex');
    const p = this.pathFor(hash);
    if (await this.has(hash)) return hash;
    await mkdir(path.dirname(p), { recursive: true });
    const tmp = `${p}.${process.pid}.tmp`;
    await writeFile(tmp, data);
    await rename(tmp, p);
    return hash;
  }

  async get(hash: string): Promise<Buffer> {
    return readFile(this.pathFor(hash));
  }

  async has(hash: string): Promise<boolean> {
    try {
      await stat(this.pathFor(hash));
      return true;
    } catch {
      return false;
    }
  }

  async size(hash: string): Promise<number> {
    return (await stat(this.pathFor(hash))).size;
  }
}
