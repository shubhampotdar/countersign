/**
 * Backup and restore (D24). A backup is a folder: a consistent copy of the
 * database, made with SQLite's `VACUUM INTO` while the server runs, the
 * stored files that copy refers to, each checked against its hash, and
 * `backup.json` saying what is in it. A restore puts one into an empty data
 * folder, checks the database and every file, and brings the schema up to
 * date. A backup holds the instance's keys (stamps, evidence, webhook secrets):
 * keep it as safe as the data folder itself.
 */
import { createHash } from 'node:crypto';
import {
  copyFileSync,
  existsSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  writeFileSync,
} from 'node:fs';
import path from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { Db, DATABASE_FILE } from './db';

/** What `backup.json` says. */
export interface BackupManifest {
  app: 'countersign';
  /** when the database was copied */
  createdAt: string;
  /** the schema's version in the copy: the highest migration applied */
  schemaVersion: number;
  files: number;
  bytes: number;
}

export const MANIFEST = 'backup.json';
const BLOBS = 'blobs';
const HASH = /^[0-9a-f]{64}$/;

/** A backup or restore that cannot go on, with what to do instead. */
export class BackupError extends Error {
  override name = 'BackupError';
}

/** Where a stored file lives under a blobs folder, as the disk store keeps it. */
function blobPath(root: string, hash: string): string {
  return path.join(root, hash.slice(0, 2), hash.slice(2));
}

function sha256Of(file: string): string {
  return createHash('sha256').update(readFileSync(file)).digest('hex');
}

/** The stored files a database refers to: each version's, and each placed copy's. */
function referencedBlobs(database: string): string[] {
  const sql = new DatabaseSync(database, { readOnly: true });
  try {
    const rows = sql
      .prepare('SELECT blob FROM versions UNION SELECT blob FROM placed_copies')
      .all() as Array<{ blob: string }>;
    return rows.map((r) => r.blob).toSorted();
  } finally {
    sql.close();
  }
}

function schemaVersion(database: string): number {
  const sql = new DatabaseSync(database, { readOnly: true });
  try {
    const row = sql.prepare('SELECT MAX(version) AS v FROM schema_migrations').get() as
      { v: number | null } | undefined;
    return row?.v ?? 0;
  } finally {
    sql.close();
  }
}

function isEmptyOrMissing(folder: string): boolean {
  return !existsSync(folder) || readdirSync(folder).length === 0;
}

/**
 * Copy the data folder's database and files into `dest`, a folder that does
 * not exist yet or is empty. Safe while the server runs: the database is
 * copied in one read transaction, and a stored file is never changed, only
 * added, and kept a day after nothing refers to it.
 */
export function backup(
  config: { databaseFile: string; blobDir: string },
  dest: string,
  now = new Date(),
): BackupManifest {
  if (!existsSync(config.databaseFile))
    throw new BackupError(`There is no database to back up at ${config.databaseFile}.`);
  if (!isEmptyOrMissing(dest))
    throw new BackupError(`${dest} is not empty. Back up into a new folder.`);
  mkdirSync(dest, { recursive: true });
  const copy = path.join(dest, DATABASE_FILE);
  const live = new DatabaseSync(config.databaseFile, { readOnly: true });
  try {
    // wait for a writer rather than fail; the copy is one consistent moment
    live.exec('PRAGMA busy_timeout = 10000');
    live.prepare('VACUUM INTO ?').run(copy);
  } finally {
    live.close();
  }
  let bytes = 0;
  const hashes = referencedBlobs(copy);
  for (const hash of hashes) {
    if (!HASH.test(hash))
      throw new BackupError(`The database names a file "${hash}" that is not a hash.`);
    const from = blobPath(config.blobDir, hash);
    if (!existsSync(from))
      throw new BackupError(
        `The stored file ${hash} is missing from ${config.blobDir}. The data folder is damaged: restore it from an earlier backup.`,
      );
    const to = blobPath(path.join(dest, BLOBS), hash);
    mkdirSync(path.dirname(to), { recursive: true });
    copyFileSync(from, to);
    if (sha256Of(to) !== hash)
      throw new BackupError(
        `The stored file ${hash} does not match its hash: it was changed or damaged on disk.`,
      );
    bytes += readFileSync(to).length;
  }
  const manifest: BackupManifest = {
    app: 'countersign',
    createdAt: now.toISOString(),
    schemaVersion: schemaVersion(copy),
    files: hashes.length,
    bytes,
  };
  writeFileSync(path.join(dest, MANIFEST), `${JSON.stringify(manifest, null, 2)}\n`);
  return manifest;
}

/** The migrations a restore applied, to bring an older backup up to date. */
export interface Restored {
  manifest: BackupManifest;
  migrated: number[];
}

/**
 * Put the backup in `from` into the data folder, which must be empty or not
 * exist: a restore never overwrites data. Checks the database's integrity
 * and every stored file's hash, then applies any newer migrations.
 */
export function restore(
  config: { dataDir: string; databaseFile: string; blobDir: string },
  from: string,
): Restored {
  const manifestFile = path.join(from, MANIFEST);
  const database = path.join(from, DATABASE_FILE);
  if (!existsSync(manifestFile) || !existsSync(database))
    throw new BackupError(`${from} is not a backup: it has no ${MANIFEST} or ${DATABASE_FILE}.`);
  const manifest = JSON.parse(readFileSync(manifestFile, 'utf8')) as BackupManifest;
  if (manifest.app !== 'countersign') throw new BackupError(`${from} is not a Countersign backup.`);
  if (!isEmptyOrMissing(config.dataDir))
    throw new BackupError(
      `The data folder ${config.dataDir} is not empty. Stop the server, move the folder aside, and restore into an empty one.`,
    );

  const check = new DatabaseSync(database, { readOnly: true });
  try {
    const result = check.prepare('PRAGMA integrity_check').get() as { integrity_check: string };
    if (result.integrity_check !== 'ok')
      throw new BackupError(`The backup's database is damaged: ${result.integrity_check}.`);
  } finally {
    check.close();
  }
  const hashes = referencedBlobs(database);
  for (const hash of hashes) {
    const file = blobPath(path.join(from, BLOBS), hash);
    if (!HASH.test(hash) || !existsSync(file) || sha256Of(file) !== hash)
      throw new BackupError(
        `The backup's stored file ${hash} is missing or damaged. Restore from another backup.`,
      );
  }

  mkdirSync(config.blobDir, { recursive: true });
  for (const hash of hashes) {
    const to = blobPath(config.blobDir, hash);
    mkdirSync(path.dirname(to), { recursive: true });
    copyFileSync(blobPath(path.join(from, BLOBS), hash), to);
  }
  copyFileSync(database, config.databaseFile);
  let migrated: number[] = [];
  Db.open(config.databaseFile, (applied) => (migrated = applied)).close();
  return { manifest, migrated };
}
