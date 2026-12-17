/**
 * Backup and restore (D24): a backup made while the instance runs, restored
 * into a fresh data folder, is the same instance at that moment: its people,
 * workspaces, versions and files, and its keys.
 */
import { existsSync, mkdirSync, mkdtempSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterAll, beforeAll, beforeEach, expect, it, vi } from 'vitest';
import { MANIFEST } from '../../src/server/backup';
import { backupCommand, type Output, restoreCommand } from '../../src/server/cli';
import { loadConfig } from '../../src/server/config';
import { evidenceKey } from '../../src/server/evidence';
import { createLogger } from '../../src/server/log';
import { openServices, type Services } from '../../src/server/services';
import { makeXlsx } from '../helpers';
import { PATIENT_TEST_MS } from './harness';

let root: string;
let printed: { out: string[]; err: string[] };
const io: Output = {
  out: (line) => printed.out.push(line),
  err: (line) => printed.err.push(line),
};

const folder = (name: string) => path.join(root, name);
const settings = (data: string) => ({ COUNTERSIGN_DATA: data, COUNTERSIGN_DEMO: 'false' });
const open = (data: string): Services =>
  openServices(loadConfig(settings(data)), createLogger('error'), { inline: true });

/** Run a command with COUNTERSIGN_DATA set to `data`. */
async function withData(data: string, run: () => Promise<number>): Promise<number> {
  vi.stubEnv('COUNTERSIGN_DATA', data);
  vi.stubEnv('COUNTERSIGN_DEMO', 'false');
  try {
    return await run();
  } finally {
    vi.unstubAllEnvs();
  }
}

let live: Services;
let original: { fileId: number; versions: number[]; bytes: Buffer[]; key: string };

beforeAll(async () => {
  root = mkdtempSync(path.join(tmpdir(), 'countersign-backup-'));
  live = open(folder('live'));
  const { db, wf, identity } = live;
  db.users.insertAccount({
    id: 'ana',
    name: 'Ana',
    title: '',
    team: '',
    initials: 'A',
    color: '#000',
    email: 'ana@example.com',
    role: 'admin',
    passwordHash: await identity.passwords.hash('a long password'),
  });
  const ws = wf.createWorkspace('Deals', '', { owner: 'ana', requiredApprovals: 0 });
  const file = await wf.addFile(ws.id, 'Model.xlsx', await makeXlsx({ S: [['Rent', 1]] }), 'ana');
  const draft = wf.startDraft(file.id, 'Rent', 'ana');
  const book = await makeXlsx({ S: [['Rent', 2]] });
  await wf.addDraftVersion(draft.id, book, 'Rent up', 'ana', 'upload', 'Model.xlsx');
  const cr = await wf.openChangeRequest(draft.id, 'Rent up', '', [], 'ana');
  await wf.merge(cr.id, {}, 'ana');
  const versions = db.versions.allOf(file.id).map((v) => v.id);
  original = {
    fileId: file.id,
    versions,
    bytes: await Promise.all(versions.map((id) => live.blobs.get(wf.version(id).blob))),
    key: evidenceKey(db).publicKey,
  };
}, 60_000);

afterAll(async () => {
  await live.close();
  rmSync(root, { recursive: true, force: true });
}, PATIENT_TEST_MS);

beforeEach(() => {
  printed = { out: [], err: [] };
});

it('backs up a running instance and restores it into a fresh data folder', async () => {
  expect(await withData(folder('live'), () => backupCommand([folder('backup')], io))).toBe(0);
  expect(printed.out[0]).toMatch(/^Backed up the database \(schema \d+\) and \d+ stored files/);
  // what happens after the backup is not in it
  await live.wf.addFile(
    live.wf.file(original.fileId).workspaceId,
    'Later.xlsx',
    await makeXlsx({ S: [['Later', 1]] }),
    'ana',
  );

  expect(await withData(folder('restored'), () => restoreCommand([folder('backup')], io))).toBe(0);
  expect(printed.out[1]).toMatch(/^Restored the backup of .* each checked\.$/);
  const back = open(folder('restored'));
  try {
    const { db, wf, identity } = back;
    expect(db.workspaces.ofMember('ana').map((w) => w.name)).toEqual(['Deals']);
    expect(db.files.countInWorkspace(wf.file(original.fileId).workspaceId)).toBe(1);
    const versions = db.versions.allOf(original.fileId).map((v) => v.id);
    expect(versions).toEqual(original.versions);
    for (const [i, id] of versions.entries())
      expect((await back.blobs.get(wf.version(id).blob)).equals(original.bytes[i])).toBe(true);
    // the same instance: its people can sign in, and its signatures verify with the same key
    expect(await identity.passwords.verify('a long password', db.users.passwordHash('ana'))).toBe(
      true,
    );
    expect(evidenceKey(db).publicKey).toBe(original.key);
  } finally {
    await back.close();
  }
}, 60_000);

it('never writes into a folder that is not empty', async () => {
  mkdirSync(folder('busy'), { recursive: true });
  writeFileSync(path.join(folder('busy'), 'note.txt'), 'mine');
  expect(await withData(folder('live'), () => backupCommand([folder('busy')], io))).toBe(1);
  expect(printed.err).toEqual([`${folder('busy')} is not empty. Back up into a new folder.`]);
  expect(await withData(folder('busy'), () => restoreCommand([folder('backup')], io))).toBe(1);
  expect(printed.err[1]).toMatch(/is not empty\. Stop the server, move the folder aside/);
  expect(readdirSync(folder('busy'))).toEqual(['note.txt']);
});

it('refuses a backup whose stored file was damaged, and leaves the data folder empty', async () => {
  expect(await withData(folder('live'), () => backupCommand([folder('damaged')], io))).toBe(0);
  const blobs = path.join(folder('damaged'), 'blobs');
  const shard = readdirSync(blobs)[0];
  const name = readdirSync(path.join(blobs, shard))[0];
  writeFileSync(path.join(blobs, shard, name), 'not the file');
  expect(await withData(folder('fresh'), () => restoreCommand([folder('damaged')], io))).toBe(1);
  expect(printed.err).toEqual([
    `The backup's stored file ${shard}${name} is missing or damaged. Restore from another backup.`,
  ]);
  expect(existsSync(path.join(folder('fresh'), 'countersign.db'))).toBe(false);
});

it('refuses a folder that is not a backup', async () => {
  mkdirSync(folder('other'), { recursive: true });
  expect(await withData(folder('fresh2'), () => restoreCommand([folder('other')], io))).toBe(1);
  expect(printed.err[0]).toBe(
    `${folder('other')} is not a backup: it has no ${MANIFEST} or countersign.db.`,
  );
});
