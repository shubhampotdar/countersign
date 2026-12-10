/**
 * Blobs as files on local disk, under the first two hex digits of their hash
 * so no folder grows too large: <root>/ab/cdef0123... Uploads are staged in
 * <root>/staging, on the same disk, so adopting one is a rename.
 */
import { createHash, randomBytes } from 'node:crypto';
import { createWriteStream } from 'node:fs';
import { mkdir, readdir, readFile, rename, rm, stat, utimes, writeFile } from 'node:fs/promises';
import path from 'node:path';
import type { Readable } from 'node:stream';
import { pipeline } from 'node:stream/promises';
import { BLOB_HASH, type BlobStore, type StagedFile, type StoredBlob } from './blob-store';

const PREFIX = /^[a-f0-9]{2}$/;

/** Whether the file exists; a store that finds it again marks it as stored just now. */
async function touch(file: string): Promise<boolean> {
  const now = new Date();
  try {
    // a blob stored again is young again, so collection does not take it before it is used
    await utimes(file, now, now);
    return true;
  } catch {
    return false;
  }
}

/** Whether a file was last written long enough ago that no request is still writing it. */
async function stale(file: string): Promise<boolean> {
  const info = await stat(file).catch(() => null);
  return info !== null && info.mtimeMs < Date.now() - 10 * 60_000;
}

export class DiskBlobStore implements BlobStore {
  readonly stagingDir: string;

  constructor(private readonly root: string) {
    this.stagingDir = path.join(root, 'staging');
  }

  private pathFor(hash: string): string {
    // the hash names a file, so anything else could reach outside the folder
    if (!BLOB_HASH.test(hash)) throw new Error('Invalid content hash');
    return path.join(this.root, hash.slice(0, 2), hash.slice(2));
  }

  async put(data: Buffer): Promise<string> {
    const hash = createHash('sha256').update(data).digest('hex');
    const target = this.pathFor(hash);
    if (await touch(target)) return hash;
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

  async size(hash: string): Promise<number> {
    return (await stat(this.pathFor(hash))).size;
  }

  async stage(data: Readable): Promise<StagedFile> {
    await mkdir(this.stagingDir, { recursive: true });
    const file = path.join(this.stagingDir, `${randomBytes(12).toString('hex')}.upload`);
    const hash = createHash('sha256');
    let size = 0;
    data.on('data', (chunk: Buffer) => {
      hash.update(chunk);
      size += chunk.length;
    });
    try {
      await pipeline(data, createWriteStream(file, { flags: 'wx' }));
    } catch (e) {
      await rm(file, { force: true });
      throw e;
    }
    return { path: file, sha256: hash.digest('hex'), size };
  }

  async adopt(file: StagedFile): Promise<string> {
    const target = this.pathFor(file.sha256);
    if (await touch(target)) {
      await rm(file.path, { force: true });
      return file.sha256;
    }
    await mkdir(path.dirname(target), { recursive: true });
    await rename(file.path, target);
    return file.sha256;
  }

  async *list(): AsyncIterable<StoredBlob> {
    let prefixes: string[];
    try {
      prefixes = (await readdir(this.root)).filter((name) => PREFIX.test(name));
    } catch {
      return;
    }
    for (const prefix of prefixes) {
      for (const rest of await readdir(path.join(this.root, prefix))) {
        const hash = prefix + rest;
        // a half-written `.tmp` is not a blob
        if (!BLOB_HASH.test(hash)) continue;
        const info = await stat(path.join(this.root, prefix, rest)).catch(() => null);
        if (info) yield { hash, storedAt: info.mtimeMs };
      }
    }
  }

  async *staged(): AsyncIterable<{ path: string; writtenAt: number }> {
    let names: string[];
    try {
      names = await readdir(this.stagingDir);
    } catch {
      return;
    }
    for (const name of names) {
      const file = path.join(this.stagingDir, name);
      const info = await stat(file).catch(() => null);
      if (info) yield { path: file, writtenAt: info.mtimeMs };
    }
  }

  async collect(hash: string, olderThan: number, inUse = () => false): Promise<boolean> {
    const file = this.pathFor(hash);
    const aside = `${file}.collect`;
    // moved aside first: a store of the same bytes from now on writes the file anew
    try {
      await rename(file, aside);
    } catch {
      return false;
    }
    const info = await stat(aside).catch(() => null);
    // a version or placed copy may have come to use it since it was listed
    if ((info && info.mtimeMs >= olderThan) || inUse()) {
      // stored again just before it was moved: put it back, unless it was written anew
      if (await this.has(hash)) await rm(aside, { force: true });
      else await rename(aside, file);
      return false;
    }
    await rm(aside, { force: true });
    return true;
  }

  async recover(): Promise<{ restored: number; removed: number }> {
    const done = { restored: 0, removed: 0 };
    let prefixes: string[];
    try {
      prefixes = (await readdir(this.root)).filter((name) => PREFIX.test(name));
    } catch {
      return done;
    }
    for (const prefix of prefixes)
      for (const name of await readdir(path.join(this.root, prefix))) {
        const file = path.join(this.root, prefix, name);
        const hash = prefix + name.slice(0, name.indexOf('.'));
        if (name.endsWith('.collect') && BLOB_HASH.test(hash) && !(await this.has(hash))) {
          await rename(file, this.pathFor(hash));
          done.restored++;
        } else if (name.endsWith('.collect') || (name.endsWith('.tmp') && (await stale(file)))) {
          // the same bytes were stored again, or a write never finished (requests may be
          // arriving already: one being written now is young)
          await rm(file, { force: true });
          done.removed++;
        }
      }
    return done;
  }

  async deleteStaged(file: string): Promise<void> {
    // only a file in the staging folder
    if (path.dirname(file) !== this.stagingDir) throw new Error('Not a staged file');
    await rm(file, { force: true });
  }
}
