/**
 * One server per data folder, enforced: a second start on a folder with a
 * live server refuses, saying so, before it touches anything (it would let go
 * of the first one's claims, and their writes would commit with no answer
 * kept). A server that stopped lets the next start in at once; one that died
 * blocks it no longer than the heartbeat. Commands and backups that open the
 * database beside a running server are not servers, and are not blocked.
 */
import { chmodSync, mkdtempSync, readdirSync, rmSync } from 'node:fs';
import { createServer } from 'node:net';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { Db, DATABASE_FILE } from '../../src/server/db';
import { ServerLock } from '../../src/server/db/tables/server-lock';
import { createLogger } from '../../src/server/log';
import { serve, StartupError } from '../../src/server/serve';
import { PATIENT, PATIENT_TEST_MS } from './harness';

/**
 * Quick enough for a test: a beat every 100 ms, dead after 2 seconds without one. A loaded
 * machine can stall a beat for most of that window and the live server still holds its folder.
 */
const TIMING = { beatMs: 100, staleMs: 2_000 };

let root: string;
beforeAll(() => {
  root = mkdtempSync(path.join(tmpdir(), 'countersign-one-server-'));
});
afterAll(() => rmSync(root, { recursive: true, force: true }));

async function freePort(): Promise<number> {
  const probe = createServer();
  await new Promise<void>((resolve) => probe.listen(0, '127.0.0.1', resolve));
  const address = probe.address();
  await new Promise<void>((resolve) => probe.close(() => resolve()));
  return typeof address === 'object' && address ? address.port : 0;
}

interface Running {
  lines: Array<Record<string, unknown>>;
  /** how long it took to say it is running */
  tookMs: number;
  /** its exit code, once it stops */
  served: Promise<number>;
  stop(): Promise<number>;
}

const running: Running[] = [];
afterEach(async () => {
  vi.restoreAllMocks();
  for (const r of running.splice(0)) await r.stop();
}, PATIENT_TEST_MS);

const REAL_NOW = Date.now.bind(Date);
const HOUR = 3_600_000;

/**
 * A live server elsewhere holding `dir`: it beats on time, writing its own
 * clock's time; stop() stops it beating, as a crash would.
 */
function liveElsewhere(dir: string): { stop(): void } {
  const db = Db.open(path.join(dir, DATABASE_FILE));
  const server = { start: 'a-live-server-elsewhere', host: 'elsewhere', pid: 7 };
  db.serverLock.take(server, REAL_NOW());
  const beating = setInterval(() => db.serverLock.beat(server.start, REAL_NOW()), TIMING.beatMs);
  return {
    stop: () => {
      clearInterval(beating);
      db.close();
    },
  };
}

/** Start a server on `dir`; resolves once it is running, rejects if it cannot start. */
async function start(dir: string): Promise<Running> {
  const lines: Array<Record<string, unknown>> = [];
  let said: (() => void) | undefined;
  const started = new Promise<void>((resolve) => (said = resolve));
  const log = createLogger('debug', (line) => {
    lines.push(JSON.parse(line));
    if (line.includes('is running')) said?.();
  });
  const abort = new AbortController();
  const began = Date.now();
  const served = serve({
    env: {
      COUNTERSIGN_DIST: path.join(root, 'no-web'),
      COUNTERSIGN_DATA: dir,
      COUNTERSIGN_PORT: String(await freePort()),
    },
    log,
    signal: abort.signal,
    oneServer: TIMING,
  });
  await Promise.race([started, served]);
  const r: Running = {
    lines,
    tookMs: Date.now() - began,
    served,
    stop: async () => {
      abort.abort();
      return served;
    },
  };
  running.push(r);
  return r;
}

/** What a server that died left in the database: its start, last seen `agoMs` ago. */
function diedHere(dir: string, agoMs: number): void {
  const db = Db.open(path.join(dir, DATABASE_FILE));
  db.serverLock.take(
    { start: 'a-server-that-died', host: 'elsewhere', pid: 1 },
    Date.now() - agoMs,
  );
  db.close();
}

describe('one server per data folder', () => {
  it('refuses a second start while the first lives, saying so, and leaves the first alone', async () => {
    const dir = path.join(root, 'live');
    const first = await start(dir);
    const second = start(dir);
    await expect(second).rejects.toBeInstanceOf(StartupError);
    await expect(second).rejects.toThrow(
      /^The server cannot start: another Countersign server is running on this data folder \(.*live\), started at .* on .* \(process \d+\)\. Two servers on one folder would undo each other's work: stop that one first\. A server that stopped without saying so lets the next start in after 2 seconds\.$/,
    );
    // the first is still the one holding the folder, and still beats
    const db = Db.open(path.join(dir, DATABASE_FILE));
    const seenAt = db.serverLock.holder()?.seenAt ?? Number.POSITIVE_INFINITY;
    await vi.waitFor(() => expect(db.serverLock.holder()?.seenAt).toBeGreaterThan(seenAt), PATIENT);
    db.close();
    expect(first.lines.map((l) => l.level)).not.toContain('error');
  });

  it('lets the next start in at once after the first stops', async () => {
    const dir = path.join(root, 'stopped');
    const first = await start(dir);
    running.splice(running.indexOf(first), 1);
    expect(await first.stop()).toBe(0);
    const next = await start(dir);
    expect(next.tookMs).toBeLessThan(TIMING.staleMs);
  });

  it('lets the next start in after a server that died, once the heartbeat is missed', async () => {
    const dir = path.join(root, 'died');
    diedHere(dir, 0);
    const next = await start(dir);
    expect(next.tookMs).toBeGreaterThanOrEqual(TIMING.staleMs);
    expect(next.tookMs).toBeLessThan(TIMING.staleMs * 3);
    expect(next.lines.map((l) => l.message)).toContain(
      'The last server on this data folder stopped without saying so; starting in its place',
    );
  });

  it('waits out the window after a server that died long ago, saying so: its time is not trusted', async () => {
    const dir = path.join(root, 'died-long-ago');
    diedHere(dir, 60_000);
    const next = await start(dir);
    expect(next.tookMs).toBeGreaterThanOrEqual(TIMING.staleMs);
    const waiting = next.lines.filter((l) => String(l.message).startsWith('Waiting'));
    expect(waiting).toHaveLength(1);
    expect(waiting[0]).toMatchObject({ level: 'info', seconds: TIMING.staleMs / 1000 });
  });

  it('waits out the window after a restore that carries a fresh heartbeat, then starts', async () => {
    // a backup of a running server, restored: its lock row says "seen just now", and nobody beats
    const dir = path.join(root, 'restored');
    const db = Db.open(path.join(dir, DATABASE_FILE));
    db.serverLock.take({ start: 'the-server-backed-up', host: 'old-host', pid: 3 }, REAL_NOW());
    for (let i = 0; i < 50; i++) db.serverLock.beat('the-server-backed-up', REAL_NOW() + HOUR);
    db.close();
    const next = await start(dir);
    expect(next.tookMs).toBeGreaterThanOrEqual(TIMING.staleMs);
  });

  for (const [name, clock] of [
    ['an hour ahead', () => REAL_NOW() + HOUR],
    ['an hour behind', () => REAL_NOW() - HOUR],
  ] as const)
    it(`refuses while a live server holds the folder, this machine's clock ${name} of it`, async () => {
      const dir = path.join(root, `clock-${name.replaceAll(' ', '-')}`);
      const other = liveElsewhere(dir);
      vi.spyOn(Date, 'now').mockImplementation(clock);
      try {
        await expect(start(dir)).rejects.toBeInstanceOf(StartupError);
      } finally {
        other.stop();
      }
    });

  it('refuses while a live server holds the folder, this clock jumping an hour during the watch', async () => {
    const dir = path.join(root, 'clock-jumps');
    const other = liveElsewhere(dir);
    let jumped = 0;
    // every look at the clock after the first is an hour later than the one before
    vi.spyOn(Date, 'now').mockImplementation(() => REAL_NOW() + HOUR * jumped++);
    try {
      await expect(start(dir)).rejects.toBeInstanceOf(StartupError);
    } finally {
      other.stop();
    }
  });

  it('stops, rather than serve on, if another start took the folder while it could not beat', async () => {
    const dir = path.join(root, 'taken');
    const first = await start(dir);
    const db = Db.open(path.join(dir, DATABASE_FILE));
    db.serverLock.take({ start: 'a-later-start', host: 'elsewhere', pid: 2 }, Date.now());
    // not a clean stop: the exit code says so, as the log line says why
    await expect(first.served).resolves.toBe(1);
    expect(first.lines.map((l) => l.message)).toContain(
      'Another server took this data folder while this one could not say it still held it; stopping',
    );
    // what stopped lets go of nothing that is not its own
    expect(db.serverLock.holder()?.start).toBe('a-later-start');
    db.close();
  });

  it('says what to do when the database file is read-only', async () => {
    const dir = path.join(root, 'read-only');
    const first = await start(dir);
    running.splice(running.indexOf(first), 1);
    await first.stop();
    const files = readdirSync(dir).filter((f) => f.startsWith(DATABASE_FILE));
    for (const f of files) chmodSync(path.join(dir, f), 0o444);
    try {
      const refused = start(dir);
      await expect(refused).rejects.toBeInstanceOf(StartupError);
      await expect(refused).rejects.toThrow(
        /^The server cannot start: the database \(.*\) is read-only\. The server must be able to write to it: check the permissions of COUNTERSIGN_DATA and the files in it\.$/,
      );
    } finally {
      for (const f of files) chmodSync(path.join(dir, f), 0o644);
    }
  });

  it('says what to do when the disk is full as it takes the folder', async () => {
    const dir = path.join(root, 'full');
    vi.spyOn(ServerLock.prototype, 'take').mockImplementation(() => {
      // as node:sqlite reports SQLITE_FULL
      throw Object.assign(new Error('database or disk is full'), {
        code: 'ERR_SQLITE_ERROR',
        errcode: 13,
      });
    });
    const refused = start(dir);
    await expect(refused).rejects.toBeInstanceOf(StartupError);
    await expect(refused).rejects.toThrow(
      /^The server cannot start: the database \(.*\) cannot be written: the disk is full\. Free some space, then start again\.$/,
    );
  });

  it('does not block what opens the database beside a running server', async () => {
    const dir = path.join(root, 'beside');
    await start(dir);
    // an admin command or a backup: opens, reads and writes, and closes
    const db = Db.open(path.join(dir, DATABASE_FILE));
    db.users.insertAccount({
      id: 'made-by-a-command',
      name: 'Cora',
      title: '',
      team: '',
      initials: 'C',
      color: '#000',
      email: 'cora@example.com',
      role: 'admin',
      passwordHash: null,
    });
    expect(db.users.get('made-by-a-command')?.name).toBe('Cora');
    db.close();
  });
});
