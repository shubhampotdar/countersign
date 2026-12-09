/** The long-lived objects the server works with, opened once at startup. */
import { type IdentityCore, identityLimits, type IdentitySettings } from './auth/core';
import { Passwords } from './auth/passwords';
import { sweepSessions } from './auth/sessions';
import type { BlobStore } from './blobs/blob-store';
import { DiskBlobStore } from './blobs/disk-blob-store';
import type { Config } from './config';
import { Db } from './db';
import { errorFields, type Logger } from './log';
import { Workflow } from './workflow';

/** How often ended sessions and reset links are deleted. */
const SWEEP_EVERY_MS = 60 * 60 * 1000;

export interface Services {
  db: Db;
  blobs: BlobStore;
  wf: Workflow;
  identity: IdentityCore;
}

/** Read through Date each time, as the stored timestamps are, so a test that moves the clock moves both. */
const now = (): number => Date.now();

/** Accounts, sessions and tokens over `db`; tests pass cheaper password hashing. */
export function openIdentity(
  db: Db,
  settings: IdentitySettings,
  passwords: Passwords = new Passwords(),
): IdentityCore {
  return { db, passwords, limits: identityLimits(now), settings, now };
}

/** Open the database (bringing its schema up to date) and the blob store. */
export function openServices(
  config: Pick<Config, 'databaseFile' | 'blobDir' | 'sessionIdleMs' | 'sessionMaxMs' | 'demo'>,
  log: Logger,
): Services {
  const db = Db.open(config.databaseFile);
  const blobs = new DiskBlobStore(config.blobDir);
  const { sessionIdleMs, sessionMaxMs, demo } = config;
  return {
    db,
    blobs,
    wf: new Workflow(db, blobs, log),
    identity: openIdentity(db, { sessionIdleMs, sessionMaxMs, demo }),
  };
}

/** Delete ended sessions and reset links every hour, and once now; returns a function that stops it. */
export function startSweeping(identity: IdentityCore, log: Logger): () => void {
  const sweep = (): void => {
    try {
      const sessions = sweepSessions(identity);
      const resets = identity.db.passwordResets.deleteExpired(
        new Date(identity.now()).toISOString(),
      );
      if (sessions || resets) log.debug('Deleted what had ended', { sessions, resets });
    } catch (e) {
      log.error('Deleting ended sessions failed', errorFields(e));
    }
  };
  sweep();
  const timer = setInterval(sweep, SWEEP_EVERY_MS);
  // a sweep due is no reason to keep the process alive
  timer.unref();
  return () => clearInterval(timer);
}
