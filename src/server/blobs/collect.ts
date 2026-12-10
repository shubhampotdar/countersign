/**
 * Blob collection: delete stored files no version refers to, and uploads left
 * in the staging folder. A file is kept for a grace period after it was last
 * stored, since it may be about to be referred to: a returned copy waits there
 * until its person turns it into a draft, and an upload is stored before its
 * version is written.
 */
import type { Db } from '../db';
import { errorFields, type Logger } from '../log';
import type { BlobStore } from './blob-store';

const HOUR_MS = 60 * 60 * 1000;
/** How long an unreferenced file is kept after it was last stored. */
export const BLOB_GRACE_MS = 24 * HOUR_MS;
/** How long an upload may sit in the staging folder: no request takes this long. */
export const STAGED_GRACE_MS = HOUR_MS;
/** How often collection runs. */
const COLLECT_EVERY_MS = HOUR_MS;

export interface Collected {
  blobs: number;
  staged: number;
}

export async function collectBlobs(
  db: Db,
  blobs: BlobStore,
  now = Date.now(),
  graceMs = BLOB_GRACE_MS,
  stagedGraceMs = STAGED_GRACE_MS,
): Promise<Collected> {
  const collected: Collected = { blobs: 0, staged: 0 };
  const cutoff = now - graceMs;
  const used = (hash: string): boolean =>
    db.versions.usesBlob(hash) || db.placedCopies.holds(hash, Date.now());
  db.placedCopies.prune(now);
  db.idempotency.prune(now);
  for await (const blob of blobs.list()) {
    if (blob.storedAt >= cutoff || used(blob.hash)) continue;
    if (await blobs.collect(blob.hash, cutoff, () => used(blob.hash))) collected.blobs++;
  }
  for await (const file of blobs.staged()) {
    if (file.writtenAt >= now - stagedGraceMs) continue;
    await blobs.deleteStaged(file.path);
    collected.staged++;
  }
  return collected;
}

/**
 * Collect every hour, and once now, after tidying up what a process stopped
 * part way left behind; returns a function that stops it.
 */
export function startCollecting(db: Db, blobs: BlobStore, log: Logger): () => void {
  let running = false;
  let recovered = false;
  const recover = async (): Promise<void> => {
    if (recovered) return;
    recovered = true;
    const done = await blobs.recover();
    if (done.restored || done.removed) log.info('Tidied up stored files left part way', done);
  };
  const run = (): void => {
    if (running) return;
    running = true;
    recover()
      .then(() => collectBlobs(db, blobs))
      .then((collected) => {
        if (collected.blobs || collected.staged)
          log.info('Deleted files nothing refers to', { ...collected });
      })
      .catch((e: unknown) => log.error('Deleting files nothing refers to failed', errorFields(e)))
      .finally(() => {
        running = false;
      });
  };
  run();
  const timer = setInterval(run, COLLECT_EVERY_MS);
  // collection due is no reason to keep the process alive
  timer.unref();
  return () => clearInterval(timer);
}
