/**
 * One server per data folder, enforced: a second start on a folder with a
 * live server refuses, saying so, before it touches anything (it would let go
 * of the first one's claims, and their writes would commit with no answer
 * kept). A server that stopped lets the next start in at once; one that died
 * blocks it no longer than the heartbeat. Commands and backups that open the
 * database beside a running server are not servers, and are not blocked.
 */
import { mkdtempSync, rmSync } from 'node:fs';
import { createServer } from 'node:net';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterAll, afterEach, beforeAll, describe, expect, it } from 'vitest';
import { Db, DATABASE_FILE } from '../../src/server/db';
import { createLogger } from '../../src/server/log';
import { serve, StartupError } from '../../src/server/serve';

/** Quick enough for a test: a beat every 40 ms, dead after 400 ms without one. */
const TIMING = { beatMs: 40, staleMs: 400 };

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
  for (const r of running.splice(0)) await r.stop();
});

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
      /^The server cannot start: another Countersign server is running on this data folder \(.*live\), started at .* on .* \(process \d+\)\. Two servers on one folder would undo each other's work: stop that one first\. A server that stopped without saying so lets the next start in after 0\.4 seconds\.$/,
    );
    // the first is still the one holding the folder, and still beats
    const db = Db.open(path.join(dir, DATABASE_FILE));
    const seenAt = db.serverLock.holder()?.seenAt ?? Number.POSITIVE_INFINITY;
    await new Promise((resolve) => setTimeout(resolve, TIMING.beatMs * 3));
    expect(db.serverLock.holder()?.seenAt).toBeGreaterThan(seenAt);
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
    expect(next.tookMs).toBeLessThan(TIMING.staleMs + 2000);
    expect(next.lines.map((l) => l.message)).toContain(
      'The last server on this data folder stopped without saying so; starting in its place',
    );
  });

  it('lets the next start in at once after a server that died long ago', async () => {
    const dir = path.join(root, 'died-long-ago');
    diedHere(dir, 60_000);
    const next = await start(dir);
    expect(next.tookMs).toBeLessThan(TIMING.staleMs);
  });

  it('stops, rather than serve on, if another start took the folder while it could not beat', async () => {
    const dir = path.join(root, 'taken');
    const first = await start(dir);
    const db = Db.open(path.join(dir, DATABASE_FILE));
    db.serverLock.take({ start: 'a-later-start', host: 'elsewhere', pid: 2 }, Date.now());
    await expect(first.served).resolves.toBe(0);
    expect(first.lines.map((l) => l.message)).toContain(
      'Another server took this data folder while this one could not say it still held it; stopping',
    );
    // what stopped lets go of nothing that is not its own
    expect(db.serverLock.holder()?.start).toBe('a-later-start');
    db.close();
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
