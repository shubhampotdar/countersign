/**
 * Blob collection: stored files no version refers to are deleted once their
 * grace period has passed, and uploads left staged after an hour; anything a
 * version refers to, or stored again just now, stays.
 */
import { readFileSync, utimesSync } from 'node:fs';
import path from 'node:path';
import { Readable } from 'node:stream';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { BLOB_GRACE_MS, collectBlobs, STAGED_GRACE_MS } from '../../src/server/blobs/collect';
import { addPeople, openTestServices, type TestServices } from './harness';

let services: TestServices;

beforeEach(() => {
  services = openTestServices();
  addPeople(services, [['ana', 'Ana', 'Analyst']]);
});

afterEach(() => services.close());

const blobPath = (hash: string): string =>
  path.join(services.root, 'blobs', hash.slice(0, 2), hash.slice(2));

/** Make a file look as if it was last written `ms` ago. */
function age(file: string, ms: number): void {
  const at = new Date(Date.now() - ms);
  utimesSync(file, at, at);
}

describe('blob collection', () => {
  it('deletes what nothing refers to once its grace period has passed', async () => {
    const { blobs, db } = services;
    const old = await blobs.put(Buffer.from('a copy nobody turned into a draft'));
    const fresh = await blobs.put(Buffer.from('a copy returned a minute ago'));
    age(blobPath(old), BLOB_GRACE_MS + 60_000);
    age(blobPath(fresh), 60_000);
    expect(await collectBlobs(db, blobs)).toEqual({ blobs: 1, staged: 0 });
    expect(await blobs.has(old)).toBe(false);
    expect(await blobs.has(fresh)).toBe(true);
  });

  it('keeps every file a version refers to, however old', async () => {
    const { blobs, db, wf } = services;
    const workspace = wf.createWorkspace('Deals', '', { members: { ana: 'owner' } });
    const bytes = readFileSync(path.resolve('examples/Office Lease - as sent to tenant.docx'));
    const file = await wf.addFile(workspace.id, 'Lease.docx', bytes, 'ana');
    const blob = wf.version(file.mainVersionId).blob;
    age(blobPath(blob), 10 * BLOB_GRACE_MS);
    expect(await collectBlobs(db, blobs)).toEqual({ blobs: 0, staged: 0 });
    expect(await blobs.has(blob)).toBe(true);
  });

  it('keeps a file stored again after it was listed', async () => {
    const { blobs } = services;
    const hash = await blobs.put(Buffer.from('uploaded again'));
    age(blobPath(hash), BLOB_GRACE_MS + 60_000);
    const cutoff = Date.now() - BLOB_GRACE_MS;
    // between the listing and the deletion, the same bytes arrive again
    await blobs.put(Buffer.from('uploaded again'));
    expect(await blobs.collect(hash, cutoff)).toBe(false);
    expect(await blobs.has(hash)).toBe(true);
  });

  it('deletes uploads left in the staging folder after an hour', async () => {
    const { blobs, db } = services;
    const left = await blobs.stage(Readable.from([Buffer.from('a request that never finished')]));
    const current = await blobs.stage(Readable.from([Buffer.from('a request still running')]));
    age(left.path, STAGED_GRACE_MS + 60_000);
    expect(await collectBlobs(db, blobs)).toEqual({ blobs: 0, staged: 1 });
    const still: string[] = [];
    for await (const file of blobs.staged()) still.push(file.path);
    expect(still).toEqual([current.path]);
  });
});
