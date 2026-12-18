/** The long-lived objects the server works with, opened once at startup. */
import {
  DEMO_ADDRESS_TIMES,
  type IdentityCore,
  identityLimits,
  type IdentitySettings,
} from './auth/core';
import { Passwords } from './auth/passwords';
import { sweepSessions } from './auth/sessions';
import { existsSync } from 'node:fs';
import type { BlobStore } from './blobs/blob-store';
import { DiskBlobStore } from './blobs/disk-blob-store';
import type { Config } from './config';
import { Db } from './db';
import { errorFields, type Logger } from './log';
import type { EngineWork } from './work/engine-work';
import { InlineWork } from './work/inline';
import { EnginePool } from './work/pool';
import { Workflow } from './workflow';
import { idleWebhooks, type WebhookControl } from './background';

/** How often ended sessions and reset links are deleted. */
const SWEEP_EVERY_MS = 60 * 60 * 1000;
/** How often the limits on attempts forget windows that have ended. */
const SWEEP_LIMITS_EVERY_MS = 60 * 1000;

export interface Services {
  db: Db;
  blobs: BlobStore;
  wf: Workflow;
  identity: IdentityCore;
  /** where engine work runs: worker threads in the server, the calling thread in scripts */
  engine: EngineWork;
  /** the webhook sender, as routes need it; idle until the server starts it (background.ts) */
  webhooks: WebhookControl;
  /** Stop the engine's workers, then close the database. */
  close(): Promise<void>;
}

/** Read through Date each time, as the stored timestamps are, so a test that moves the clock moves both. */
const now = (): number => Date.now();

/** Accounts, sessions and tokens over `db`; tests pass cheaper password hashing. */
export function openIdentity(
  db: Db,
  settings: IdentitySettings,
  passwords: Passwords = new Passwords(),
): IdentityCore {
  return {
    db,
    passwords,
    limits: identityLimits(now),
    addressLimits: identityLimits(now, DEMO_ADDRESS_TIMES, ' from your network address'),
    settings,
    now,
  };
}

/**
 * The data folder holds the wrong kind of database for the mode: real data in
 * demo mode, or the demo's sample data outside it (D9).
 */
export class DatabaseKindError extends Error {
  override name = 'DatabaseKindError';
}

type OpenConfig = Pick<
  Config,
  | 'dataDir'
  | 'databaseFile'
  | 'blobDir'
  | 'sessionIdleMs'
  | 'sessionMaxMs'
  | 'demo'
  | 'limits'
  | 'workers'
  | 'taskTimeoutMs'
  | 'taskQueue'
  | 'tasksPerPerson'
  | 'cacheBytes'
  | 'modelCacheBytes'
  | 'workerHeapMb'
  | 'email'
  | 'webhooksAllowPrivate'
> &
  Partial<Pick<Config, 'workspacesPerPerson'>>;

/**
 * Where engine work runs. The server gives it worker threads, each with its
 * own heap limit, so no file can exhaust the process that answers requests
 * (D12); a script that runs one task at a time runs it in its own thread.
 */
export function openEngine(config: OpenConfig, log: Logger, inline = false): EngineWork {
  const settings = {
    blobDir: config.blobDir,
    limits: config.limits,
    modelCacheBytes: config.modelCacheBytes,
    demo: config.demo,
  };
  if (inline) return new InlineWork(settings);
  return new EnginePool(
    {
      ...settings,
      workers: config.workers,
      heapMb: config.workerHeapMb,
      taskTimeoutMs: config.taskTimeoutMs,
      taskQueue: config.taskQueue,
      tasksPerPerson: config.tasksPerPerson,
    },
    log,
  );
}

/** Why demo mode cannot open this database, or null when it can. */
function demoProblem(db: Db, dataDir: string): string | null {
  if (!db.instance.isDemo())
    return `COUNTERSIGN_DEMO is true, but the data in ${dataDir} is not the demo's sample data, and demo mode would let anyone act as anyone in it. Set COUNTERSIGN_DEMO=false to run it as a real instance, or point COUNTERSIGN_DATA at another folder for the demo.`;
  const accounts = db.users.countAccounts();
  if (accounts)
    return `COUNTERSIGN_DEMO is true, but the data in ${dataDir} has ${accounts} account${accounts === 1 ? '' : 's'} with a password, and demo mode would let anyone act as them. Set COUNTERSIGN_DEMO=false, or point COUNTERSIGN_DATA at another folder for the demo.`;
  return null;
}

/**
 * A database is the demo's or a real instance's for life (D9). Demo mode lets
 * anyone act as anyone, so it opens only a database the demo's seed made; a
 * real instance never opens one, since its sample people need no password and
 * its stamp key is public. Throws a DatabaseKindError, with the database closed.
 */
function checkKind(db: Db, config: OpenConfig): void {
  const problem = config.demo
    ? demoProblem(db, config.dataDir)
    : db.instance.isDemo()
      ? `The data in ${config.dataDir} is the demo's sample data, which never runs as a real instance. Set COUNTERSIGN_DEMO=true to run the demo, or point COUNTERSIGN_DATA at another folder to start a real instance.`
      : null;
  if (!problem) return;
  db.close();
  throw new DatabaseKindError(problem);
}

/**
 * Outside demo mode, nobody without a password can have signed in with one:
 * any session or token such a person has is left from demo mode or from
 * before a reset, and ends here. A second line of defence behind checkKind.
 */
function endPasswordlessAccess(db: Db, log: Logger): void {
  const ended = db.tx(() => ({
    sessions: db.sessions.deleteOfPasswordless(),
    tokens: db.apiTokens.deleteOfPasswordless(),
  }));
  if (ended.sessions || ended.tokens)
    log.warn('Ended the sessions and API tokens of people without a password', ended);
}

/**
 * Open the database (bringing its schema up to date) and the blob store.
 * Demo mode never creates a database: the demo's seed makes it.
 */
export function openServices(
  config: OpenConfig,
  log: Logger,
  options: { inline?: boolean } = {},
): Services {
  if (config.demo && config.databaseFile !== ':memory:' && !existsSync(config.databaseFile))
    throw new DatabaseKindError(
      `COUNTERSIGN_DEMO is true, but there is no demo data in ${config.dataDir} yet: \`npm run demo\` seeds it and starts the demo.`,
    );
  const db = Db.open(config.databaseFile);
  checkKind(db, config);
  if (!config.demo) endPasswordlessAccess(db, log);
  const blobs = new DiskBlobStore(config.blobDir);
  const { sessionIdleMs, sessionMaxMs, demo, workspacesPerPerson } = config;
  const engine = openEngine(config, log, options.inline);
  return {
    db,
    blobs,
    engine,
    wf: new Workflow(db, blobs, log, engine, config.cacheBytes),
    identity: openIdentity(db, {
      sessionIdleMs,
      sessionMaxMs,
      demo,
      email: config.email !== null,
      ...(workspacesPerPerson === undefined ? {} : { workspacesPerPerson }),
    }),
    webhooks: idleWebhooks(config.webhooksAllowPrivate),
    close: async () => {
      await engine.close();
      db.close();
    },
  };
}

/**
 * Delete ended sessions and reset links every hour, and once now, and forget
 * ended windows of the limits every minute; returns a function that stops it.
 */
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
  const sweepLimits = (): void => {
    for (const limit of Object.values(identity.limits)) limit.sweep();
  };
  sweep();
  const timers = [
    setInterval(sweep, SWEEP_EVERY_MS),
    setInterval(sweepLimits, SWEEP_LIMITS_EVERY_MS),
  ];
  // a sweep due is no reason to keep the process alive
  for (const timer of timers) timer.unref();
  return () => {
    for (const timer of timers) clearInterval(timer);
  };
}

/**
 * For tools that read a data folder as it is (scripts/dev): open it in the
 * mode its database was made for, the demo's or a real instance's.
 */
export function openAsItIs(config: OpenConfig, log: Logger): Services {
  // scripts/dev run one thing at a time, in their own thread
  if (!existsSync(config.databaseFile))
    throw new Error(`There is no database in ${config.dataDir}.`);
  const probe = Db.open(config.databaseFile);
  const demo = probe.instance.isDemo();
  probe.close();
  return openServices({ ...config, demo }, log, { inline: true });
}
