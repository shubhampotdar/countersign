/**
 * Running the server: read the settings (docs/configuration.md), open the
 * database and the file store, and listen until told to stop. Anything that
 * stops it from starting (a setting with a bad value, a data folder it cannot
 * use, a database newer than this server, a port that is taken) is a
 * StartupError: one plain sentence naming the setting, never a stack, and
 * exit code 1.
 */
import { randomUUID } from 'node:crypto';
import { accessSync, constants, mkdirSync } from 'node:fs';
import { createServer, type Server } from 'node:http';
import { hostname } from 'node:os';
import { setTimeout as sleep } from 'node:timers/promises';
import { APP_NAME } from '../shared/glossary';
import { createApp } from './app';
import { appOrigin, type Config, ConfigError, loadConfig, unknownSettings } from './config';
import type { Db } from './db';
import { DatabaseVersionError, MigrationError } from './db/migrate';
import type { LockHolder } from './db/tables/server-lock';
import { createLogger, errorFields, type Logger } from './log';
import { startCollecting } from './blobs/collect';
import { startBackground } from './background';
import { DatabaseKindError, openServices, type Services, startSweeping } from './services';

/** Why the server cannot start, in words for the operator. */
export class StartupError extends Error {
  override name = 'StartupError';
}

const CANNOT_START = 'The server cannot start:';

/** The settings, or a StartupError naming the one that is wrong. */
export function settingsOrFail(env: NodeJS.ProcessEnv = process.env): Config {
  try {
    return loadConfig(env);
  } catch (e) {
    if (e instanceof ConfigError) throw new StartupError(e.message, { cause: e });
    throw e;
  }
}

function codeOf(e: unknown): string | undefined {
  const code = (e as { code?: unknown } | null)?.code;
  return typeof code === 'string' ? code : undefined;
}

/** What is wrong with a folder the server could not create or write, by the system's error code. */
const FOLDER_PROBLEMS: Record<string, string> = {
  ENOTDIR: 'part of the path is a file, not a folder',
  EEXIST: 'it is a file, not a folder',
  EACCES: 'the server is not allowed to create it or write to it',
  EPERM: 'the server is not allowed to create it or write to it',
  EROFS: 'it is on a read-only file system',
  ENOSPC: 'the disk is full',
};

/** Create the data folder if it is missing and check the server can write to it. */
export function dataFolderOrFail(config: Pick<Config, 'dataDir'>, lead = CANNOT_START): void {
  try {
    mkdirSync(config.dataDir, { recursive: true });
    accessSync(config.dataDir, constants.W_OK);
  } catch (e) {
    const problem = FOLDER_PROBLEMS[codeOf(e) ?? ''];
    if (!problem) throw e;
    throw new StartupError(
      `${lead} COUNTERSIGN_DATA (${config.dataDir}) cannot be used as the data folder: ${problem}.`,
      { cause: e },
    );
  }
}

/** SQLite's result codes that mean the database file itself is the problem. */
const SQLITE_BUSY = 5;
const SQLITE_READONLY = 8;
const SQLITE_FULL = 13;
const SQLITE_CANTOPEN = 14;
const SQLITE_NOTADB = 26;

/** A StartupError for an error opening or upgrading the database, or the error itself when it is a bug. */
export function databaseProblem(
  e: unknown,
  config: Pick<Config, 'databaseFile'>,
  lead = CANNOT_START,
): unknown {
  if (e instanceof DatabaseVersionError) return new StartupError(e.message, { cause: e });
  const sqlite = e instanceof MigrationError ? e.cause : e;
  const extended = (sqlite as { errcode?: unknown } | null)?.errcode;
  // the primary result code: an extended one carries it in its low byte
  const errcode = typeof extended === 'number' ? extended & 0xff : undefined;
  const where = `the database (${config.databaseFile})`;
  if (errcode === SQLITE_BUSY)
    return new StartupError(
      `${lead} ${where} is locked by another process. Another server or command may be using the same COUNTERSIGN_DATA; stop it, or wait for it to finish, and start again.`,
      { cause: e },
    );
  if (errcode === SQLITE_NOTADB)
    return new StartupError(
      `${lead} ${where} is not a database. Check that COUNTERSIGN_DATA names the data folder.`,
      { cause: e },
    );
  if (errcode === SQLITE_READONLY)
    return new StartupError(
      `${lead} ${where} is read-only. The server must be able to write to it: check the permissions of COUNTERSIGN_DATA and the files in it.`,
      { cause: e },
    );
  if (errcode === SQLITE_FULL)
    return new StartupError(
      `${lead} ${where} cannot be written: the disk is full. Free some space, then start again.`,
      { cause: e },
    );
  if (errcode === SQLITE_CANTOPEN)
    return new StartupError(`${lead} ${where} cannot be opened.`, { cause: e });
  if (e instanceof MigrationError) return new StartupError(`${lead} ${e.message}`, { cause: e });
  return e;
}

/** The database and file store, or a StartupError when the data folder or the database cannot be used. */
export function servicesOrFail(
  config: Config,
  log: Logger,
  lead = CANNOT_START,
  options: { inline?: boolean } = {},
): Services {
  dataFolderOrFail(config, lead);
  try {
    return openServices(config, log, options);
  } catch (e) {
    if (e instanceof DatabaseKindError)
      throw new StartupError(`${lead} ${e.message}`, { cause: e });
    throw databaseProblem(e, config, lead);
  }
}

/** Listen on the configured port, or a StartupError naming the setting that is wrong. */
async function listen(server: Server, config: Pick<Config, 'port' | 'host'>): Promise<void> {
  const { port, host } = config;
  try {
    await new Promise<void>((resolve, reject) => {
      server.once('error', reject);
      server.listen({ port, host }, () => {
        server.off('error', reject);
        resolve();
      });
    });
  } catch (e) {
    const on = ` on ${host}`;
    const problems: Record<string, string> = {
      EADDRINUSE: `port ${port}${on} is already in use. Stop what is using it, or set COUNTERSIGN_PORT to another port.`,
      EACCES: `the server is not allowed to listen on port ${port}${on}. Ports below 1024 need special permission; set COUNTERSIGN_PORT to 1024 or above.`,
      EADDRNOTAVAIL: 'COUNTERSIGN_HOST is not an address of this machine.',
      ENOTFOUND: 'COUNTERSIGN_HOST is not a host name this machine can find.',
    };
    const problem = problems[codeOf(e) ?? ''];
    if (problem) throw new StartupError(`${CANNOT_START} ${problem}`, { cause: e });
    throw e;
  }
}

/** Logged first whenever demo mode starts. */
export const DEMO_WARNING =
  'Demo mode: serving the sample data without sign-in. Anyone who can reach this server can act as any of the sample people. It never opens real data.';

export interface ServeOptions {
  /** the settings; process.env when left out */
  env?: NodeJS.ProcessEnv;
  /** where lines go; standard output at the configured level when left out */
  log?: Logger;
  /** stops the server as SIGTERM does, for a caller that runs it in its own process (tests) */
  signal?: AbortSignal;
  /** how often it says it holds the data folder, and how long without that means it died (tests) */
  oneServer?: OneServerTiming;
}

/**
 * Serve until SIGTERM, SIGINT or `options.signal`; resolves with the exit code
 * once requests in flight are done. Rejects with a StartupError when the server cannot start.
 */
/**
 * Stop taking requests, give those in flight `deadlineMs` to finish, then
 * stop the engine and close the database (D24).
 */
export function stopServing(
  server: Server,
  services: Pick<Services, 'engine' | 'close'>,
  deadlineMs: number,
  log: Logger,
  /** stopped once no request is left, so whatever they did is still notified, before the database closes */
  stopBackground: () => void = () => undefined,
): Promise<void> {
  return new Promise((resolve) => {
    let serverClosed = false;
    // one deadline for both: requests, and then the engine's tasks (queued ones included)
    const deadline = setTimeout(() => {
      if (!serverClosed) {
        log.warn('Requests were still running at the shutdown deadline, and were cut off', {
          setting: 'COUNTERSIGN_SHUTDOWN_SECONDS',
        });
        server.closeAllConnections();
      }
      log.warn('The engine was still working at the shutdown deadline, and was stopped', {
        setting: 'COUNTERSIGN_SHUTDOWN_SECONDS',
      });
      services.engine
        .destroy()
        .catch((e: unknown) => log.error('Stopping the engine failed', errorFields(e)));
    }, deadlineMs);
    // the engine's workers keep the process alive until then; nothing else should
    deadline.unref();
    server.close(() => {
      serverClosed = true;
      stopBackground();
      services
        .close()
        .catch((e: unknown) => log.error('Closing the engine failed', errorFields(e)))
        .finally(() => {
          clearTimeout(deadline);
          resolve();
        });
    });
    server.closeIdleConnections();
  });
}

export interface OneServerTiming {
  beatMs: number;
  staleMs: number;
}

/** A server says it holds its data folder every 5 seconds; 15 without a word, and it died. */
export const ONE_SERVER: OneServerTiming = { beatMs: 5_000, staleMs: 15_000 };

/** The same holder, which has not beaten since: its start and its count of heartbeats. */
const sameHolder = (a: LockHolder, b: LockHolder): boolean =>
  a.start === b.start && a.beats === b.beats;

/**
 * Hold the data folder for this start, or a StartupError if a live server
 * holds it: two servers on one folder would each let go of the other's work in
 * flight (idempotency-keys.ts). A server that stopped cleanly removed its row,
 * so a restart is instant. A row left behind (a crash, a restored backup) is
 * watched for `staleMs`, timed by this process alone: if its heartbeat count
 * does not move, its server died and this start takes its place. The time the
 * row holds is never compared with this machine's clock, which may differ from
 * the holder's or jump. Only a server holds the folder: commands and backups
 * open the database beside it.
 */
async function holdTheFolder(
  db: Db,
  config: Pick<Config, 'dataDir'>,
  log: Logger,
  timing: OneServerTiming,
): Promise<{ beat(): boolean; release(): void }> {
  const me = { start: randomUUID(), host: hostname(), pid: process.pid };
  const refuse = (holder: LockHolder): never => {
    throw new StartupError(
      `${CANNOT_START} another ${APP_NAME} server is running on this data folder (${config.dataDir}), started at ${new Date(holder.startedAt).toISOString()} on ${holder.host} (process ${holder.pid}). Two servers on one folder would undo each other's work: stop that one first. A server that stopped without saying so lets the next start in after ${timing.staleMs / 1000} seconds.`,
    );
  };
  const seen = db.serverLock.holder();
  if (seen) {
    log.info('Waiting to see whether the server that last held this data folder is still running', {
      seconds: timing.staleMs / 1000,
      host: seen.host,
      pid: seen.pid,
    });
    // a monotonic clock: a clock set or jumping meanwhile neither shortens nor stretches the watch
    const until = performance.now() + timing.staleMs;
    while (performance.now() < until) {
      await sleep(Math.max(10, Math.floor(timing.beatMs / 4)));
      const now = db.serverLock.holder();
      // it stopped cleanly meanwhile
      if (!now) break;
      if (!sameHolder(now, seen)) refuse(now);
    }
  }
  db.immediate(() => {
    const now = db.serverLock.holder();
    if (now && !(seen && sameHolder(now, seen))) refuse(now);
    db.serverLock.take(me, Date.now());
  });
  if (seen && seen.start !== me.start && db.serverLock.holder()?.start === me.start)
    log.info(
      'The last server on this data folder stopped without saying so; starting in its place',
      {
        lastSeen: new Date(seen.seenAt).toISOString(),
        host: seen.host,
        pid: seen.pid,
      },
    );
  return {
    beat: () => db.serverLock.beat(me.start, Date.now()),
    release: () => db.serverLock.release(me.start),
  };
}

export async function serve(options: ServeOptions = {}): Promise<number> {
  const env = options.env ?? process.env;
  const config = settingsOrFail(env);
  const log = options.log ?? createLogger(config.logLevel);
  // the first line, so nobody misses it (D9)
  if (config.demo) log.warn(DEMO_WARNING);
  for (const name of unknownSettings(env))
    log.warn('Ignoring an environment variable that is not a setting', { variable: name });
  const services = servicesOrFail(config, log);
  const { wf, identity } = services;
  const timing = options.oneServer ?? ONE_SERVER;
  let folder: Awaited<ReturnType<typeof holdTheFolder>>;
  try {
    folder = await holdTheFolder(services.db, config, log, timing);
  } catch (e) {
    await services.close();
    // the lock is the first write a start makes: a read-only file or a full disk shows here
    throw e instanceof StartupError ? e : databaseProblem(e, config);
  }
  // set once the server runs: another start took the folder while this one could not beat
  let lost: (() => void) | undefined;
  const heartbeat = setInterval(() => {
    try {
      if (!folder.beat()) lost?.();
    } catch (e) {
      log.error('Saying this server still holds the data folder failed', errorFields(e));
    }
  }, timing.beatMs);
  heartbeat.unref();
  const letGo = (): void => {
    clearInterval(heartbeat);
    try {
      folder.release();
    } catch (e) {
      log.error('Letting go of the data folder failed', errorFields(e));
    }
  };
  // the folder is this server's alone (holdTheFolder): a write still claimed by the
  // process before this one never committed, so its key is free again
  const abandoned = services.db.idempotency.releaseAbandoned();
  if (abandoned) log.info('Let go of Idempotency-Key claims left by the last run', { abandoned });
  let draining = false;
  const server = createServer(createApp({ config, services, log, draining: () => draining }));
  const stopSweeping = startSweeping(identity, log);
  const stopCollecting = startCollecting(services.db, services.blobs, log);
  const stopWorking = startBackground(services, config, log);
  // once no request is left: the next start may let go of whatever is still claimed
  const stopBackground = (): void => {
    stopWorking();
    letGo();
  };
  try {
    await listen(server, config);
  } catch (e) {
    stopBackground();
    stopSweeping();
    stopCollecting();
    await services.close();
    throw e;
  }

  log.info(`${APP_NAME} is running`, {
    url: appOrigin(config),
    listening: `${config.host}:${config.port}`,
    demo: config.demo,
  });
  // prepare open change requests in the background so first views of large workbooks are quick
  const started = Date.now();
  wf.warmUp()
    .then(() => log.info('Open change requests prepared', { durationMs: Date.now() - started }))
    .catch((e: unknown) => log.error('Preparing open change requests failed', errorFields(e)));

  return new Promise((resolve) => {
    const onTerm = (): void => shutDown('SIGTERM');
    const onInt = (): void => shutDown('SIGINT');
    const onAbort = (): void => shutDown('abort');
    /**
     * Stop taking requests, give those in flight COUNTERSIGN_SHUTDOWN_SECONDS to
     * finish, close what is left, then stop the engine's workers and close the
     * database (D24). Idle keep-alive connections close at once.
     */
    function shutDown(signal: string, code = 0): void {
      process.off('SIGTERM', onTerm);
      process.off('SIGINT', onInt);
      options.signal?.removeEventListener('abort', onAbort);
      draining = true;
      log.info('Shutting down', { signal, deadlineMs: config.shutdownMs });
      stopSweeping();
      stopCollecting();
      void stopServing(server, services, config.shutdownMs, log, stopBackground).then(() =>
        resolve(code),
      );
    }
    lost = () => {
      clearInterval(heartbeat);
      log.error(
        'Another server took this data folder while this one could not say it still held it; stopping',
        { setting: 'COUNTERSIGN_DATA' },
      );
      // not a clean stop: whatever runs it (systemd, a container) should see that it failed
      shutDown('data folder taken', 1);
    };
    process.once('SIGTERM', onTerm);
    process.once('SIGINT', onInt);
    options.signal?.addEventListener('abort', onAbort, { once: true });
  });
}
