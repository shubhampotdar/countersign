/** The long-lived objects the server works with, opened once at startup. */
import type { BlobStore } from './blobs/blob-store';
import { DiskBlobStore } from './blobs/disk-blob-store';
import type { Config } from './config';
import { Db } from './db';
import type { Logger } from './log';
import { Workflow } from './workflow';

export interface Services {
  db: Db;
  blobs: BlobStore;
  wf: Workflow;
}

/** Open the database (bringing its schema up to date) and the blob store. */
export function openServices(
  config: Pick<Config, 'databaseFile' | 'blobDir'>,
  log: Logger,
): Services {
  const db = Db.open(config.databaseFile);
  const blobs = new DiskBlobStore(config.blobDir);
  return { db, blobs, wf: new Workflow(db, blobs, log) };
}
