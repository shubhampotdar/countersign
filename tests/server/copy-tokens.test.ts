/**
 * A placed copy's token is not the copy's content hash, which version views,
 * evidence and stamps show: it is random, for one person and one file, used
 * once, and short-lived. Every refusal reads the same.
 */
import { utimesSync } from 'node:fs';
import path from 'node:path';
import { afterEach, beforeEach, expect, it } from 'vitest';
import { collectBlobs, BLOB_GRACE_MS } from '../../src/server/blobs/collect';
import { COPY_TOKEN_MINUTES } from '../../src/shared/api/files';
import { applyEdits } from '../../src/engine/xlsx/write';
import { makeXlsx } from '../helpers';
import { addPeople, openTestServices, type TestServices, PATIENT_TEST_MS } from './harness';

let s: TestServices;
let mine = 0;
let theirs = 0;
let theirsV = 0;
let book: Buffer;

beforeEach(async () => {
  s = openTestServices();
  addPeople(s, [
    ['ana', 'Ana', 'Analyst'],
    ['eve', 'Eve', 'Outsider'],
  ]);
  const ws1 = s.wf.createWorkspace('One', '', { members: { ana: 'owner' } });
  const ws2 = s.wf.createWorkspace('Two', '', { members: { eve: 'owner' } });
  book = await makeXlsx({ Sheet1: [['Rent', 100]] });
  mine = (await s.wf.addFile(ws1.id, 'Model.xlsx', book, 'ana')).id;
  const other = await s.wf.addFile(ws2.id, 'Model.xlsx', book, 'eve');
  theirs = other.id;
  theirsV = other.mainVersionId;
}, PATIENT_TEST_MS);
afterEach(() => s.close());

const edited = () => applyEdits(book, [{ kind: 'set', sheet: 'Sheet1', addr: 'B1', input: '120' }]);
const SAME = {
  status: 409,
  message: 'Upload the copy again.',
  extra: { reason: 'copy_expired' },
};

async function refused(p: Promise<unknown>) {
  await expect(p).rejects.toMatchObject(SAME);
}

it('is not the content hash, and a content hash is no token', async () => {
  const placed = await s.wf.placeCopy(mine, await edited(), 'back.xlsx', 'ana');
  const blob = s.db.placedCopies.blobOf(placed.token);
  expect(placed.token).toMatch(/^[A-Za-z0-9_-]{43}$/);
  expect(placed.token).not.toBe(blob);
  // Eve has seen a version's hash somewhere and tries it on her own file
  const hash = s.wf.version(s.wf.file(mine).mainVersionId).blob;
  await refused(s.wf.draftFromCopy(theirs, hash, theirsV, '', '', 'x.xlsx', 'eve'));
});

it('works only for the person who placed it, on that file, once', async () => {
  const placed = await s.wf.placeCopy(mine, await edited(), 'back.xlsx', 'ana');
  const v = s.wf.file(mine).mainVersionId;
  await refused(s.wf.draftFromCopy(theirs, placed.token, theirsV, '', '', 'x.xlsx', 'eve'));
  await refused(s.wf.draftFromCopy(mine, placed.token, v, '', '', 'x.xlsx', 'eve'));
  await refused(s.wf.draftFromCopy(theirs, placed.token, theirsV, '', '', 'x.xlsx', 'ana'));
  await refused(s.wf.draftFromCopy(mine, 'A'.repeat(43), v, '', '', 'x.xlsx', 'ana'));
  await s.wf.draftFromCopy(mine, placed.token, v, '', '', 'x.xlsx', 'ana');
  await refused(s.wf.draftFromCopy(mine, placed.token, v, '', '', 'x.xlsx', 'ana'));
});

it('stops working after its time', async () => {
  const placed = await s.wf.placeCopy(mine, await edited(), 'back.xlsx', 'ana');
  s.db.placedCopies.expireAll(Date.now() - COPY_TOKEN_MINUTES * 60_000);
  const v = s.wf.file(mine).mainVersionId;
  await refused(s.wf.draftFromCopy(mine, placed.token, v, '', '', 'x.xlsx', 'ana'));
});

it('keeps a placed copy while its token works, even past the grace period', async () => {
  const placed = await s.wf.placeCopy(mine, await edited(), 'back.xlsx', 'ana');
  const blob = s.db.placedCopies.blobOf(placed.token) ?? '';
  expect(blob).toMatch(/^[a-f0-9]{64}$/);
  const file = path.join(s.root, 'blobs', blob.slice(0, 2), blob.slice(2));
  const old = new Date(Date.now() - BLOB_GRACE_MS - 60_000);
  utimesSync(file, old, old);
  expect(await collectBlobs(s.db, s.blobs)).toMatchObject({ blobs: 0 });
  expect(await s.blobs.has(blob)).toBe(true);
});

it('puts back a file that became used after it was moved aside for deletion', async () => {
  const blob = await s.blobs.put(Buffer.from('about to be used'));
  let used = false;
  // the check made once the file is aside finds a use that arrived meanwhile
  const kept = await s.blobs.collect(blob, Date.now() + 60_000, () => {
    used = true;
    return true;
  });
  expect(used).toBe(true);
  expect(kept).toBe(false);
  expect(await s.blobs.has(blob)).toBe(true);
});
