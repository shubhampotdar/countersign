/**
 * Starting the server: a port that is taken, or a data folder that cannot be
 * one, stops it with a plain message naming the setting, never a stack and
 * never a line saying it is running.
 */
import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { createServer, type Server } from 'node:net';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { Db, DATABASE_FILE } from '../../src/server/db';
import { createLogger } from '../../src/server/log';
import { MigrationError } from '../../src/server/db/migrate';
import { makeDemoDatabase } from '../../src/server/demo/data';
import { databaseProblem, DEMO_WARNING, serve, StartupError } from '../../src/server/serve';
import { PATIENT_TEST_MS } from './harness';

let root: string;
let taken: Server;
let port = 0;

beforeAll(async () => {
  root = mkdtempSync(path.join(tmpdir(), 'countersign-startup-'));
  taken = createServer();
  await new Promise<void>((resolve) => taken.listen(0, '127.0.0.1', resolve));
  const address = taken.address();
  port = typeof address === 'object' && address ? address.port : 0;
}, PATIENT_TEST_MS);

afterAll(async () => {
  await new Promise<void>((resolve) => taken.close(() => resolve()));
  rmSync(root, { recursive: true, force: true });
}, PATIENT_TEST_MS);

/** Run the server with these settings and the lines it logs; it must stop on its own. */
async function start(
  env: Record<string, string>,
): Promise<{ error: unknown; lines: Array<Record<string, unknown>> }> {
  const lines: Array<Record<string, unknown>> = [];
  const log = createLogger('debug', (line) => lines.push(JSON.parse(line)));
  const outcome = await Promise.race([
    serve({ env: { COUNTERSIGN_DIST: path.join(root, 'no-web'), ...env }, log }).then(
      (code) => `exited with ${code}`,
      (e: unknown) => e,
    ),
    new Promise((resolve) => setTimeout(() => resolve('still running after 5 seconds'), 5000)),
  ]);
  return { error: outcome, lines };
}

describe('starting the server', () => {
  it('stops with a message naming the port when the port is taken', async () => {
    const { error, lines } = await start({
      COUNTERSIGN_DATA: path.join(root, 'a'),
      COUNTERSIGN_HOST: '127.0.0.1',
      COUNTERSIGN_PORT: String(port),
    });
    expect(error).toBeInstanceOf(StartupError);
    expect((error as Error).message).toBe(
      `The server cannot start: port ${port} on 127.0.0.1 is already in use. Stop what is using it, or set COUNTERSIGN_PORT to another port.`,
    );
    expect(lines.map((l) => l.message)).not.toContain('Countersign is running');
  });

  it('stops with a plain message when another process holds the database', () => {
    const locked = Object.assign(new Error('database is locked'), { errcode: 5 });
    const config = { databaseFile: 'data/countersign.db' };
    for (const e of [locked, new MigrationError('Migration 2 failed', { cause: locked })]) {
      const problem = databaseProblem(e, config);
      expect(problem).toBeInstanceOf(StartupError);
      expect((problem as Error).message).toBe(
        'The server cannot start: the database (data/countersign.db) is locked by another process. Another server or command may be using the same COUNTERSIGN_DATA; stop it, or wait for it to finish, and start again.',
      );
    }
    const bug = new TypeError('x is undefined');
    expect(databaseProblem(bug, config)).toBe(bug);
  });

  it('stops with a message naming the data folder when it cannot be one', async () => {
    const file = path.join(root, 'a-file');
    writeFileSync(file, 'not a folder');
    const { error } = await start({
      COUNTERSIGN_DATA: path.join(file, 'data'),
      COUNTERSIGN_PORT: String(port),
    });
    expect(error).toBeInstanceOf(StartupError);
    expect((error as Error).message).toMatch(
      /^The server cannot start: COUNTERSIGN_DATA \(.*a-file\/data\) cannot be used as the data folder: part of the path is a file, not a folder\.$/,
    );
  });
});

/** A port nothing is listening on. */
async function freePort(): Promise<number> {
  const probe = createServer();
  await new Promise<void>((resolve) => probe.listen(0, '127.0.0.1', resolve));
  const address = probe.address();
  await new Promise<void>((resolve) => probe.close(() => resolve()));
  return typeof address === 'object' && address ? address.port : 0;
}

/** Run the server until it says it is running, then stop it; the lines it logged. */
async function runUntilStarted(
  env: Record<string, string>,
): Promise<Array<Record<string, unknown>>> {
  const lines: Array<Record<string, unknown>> = [];
  let running: (() => void) | undefined;
  const started = new Promise<void>((resolve) => (running = resolve));
  const log = createLogger('debug', (line) => {
    lines.push(JSON.parse(line));
    if (line.includes('is running')) running?.();
  });
  const stop = new AbortController();
  const served = serve({
    env: {
      COUNTERSIGN_DIST: path.join(root, 'no-web'),
      COUNTERSIGN_PORT: String(await freePort()),
      ...env,
    },
    log,
    signal: stop.signal,
  });
  await Promise.race([started, served]);
  stop.abort();
  await expect(served).resolves.toBe(0);
  return lines;
}

/** A data folder holding a new database, made the demo's when `demo`. */
function dataFolder(name: string, demo: boolean): { dir: string; db: Db } {
  const dir = path.join(root, name);
  const db = Db.open(path.join(dir, DATABASE_FILE));
  if (demo) makeDemoDatabase(db);
  return { dir, db };
}

const person = { name: 'Ada Admin', title: '', team: '', initials: 'AA', color: '#000' };

describe('a database is the demo’s or a real one, for life', () => {
  it('demo mode says so in its first line, and listens on this machine only', async () => {
    const { dir, db } = dataFolder('demo', true);
    db.close();
    const lines = await runUntilStarted({ COUNTERSIGN_DEMO: 'true', COUNTERSIGN_DATA: dir });
    expect(lines[0]).toMatchObject({ level: 'warn', message: DEMO_WARNING });
    expect(DEMO_WARNING).toMatch(/sample data without sign-in/);
    expect(lines.find((l) => String(l.message).endsWith('is running'))).toMatchObject({
      listening: expect.stringMatching(/^127\.0\.0\.1:\d+$/),
      demo: true,
    });
  });

  it('a real instance listens on this machine only, too, unless COUNTERSIGN_HOST is set', async () => {
    const { dir, db } = dataFolder('real-host', false);
    db.close();
    const lines = await runUntilStarted({ COUNTERSIGN_DATA: dir });
    expect(lines.find((l) => String(l.message).endsWith('is running'))).toMatchObject({
      listening: expect.stringMatching(/^127\.0\.0\.1:\d+$/),
      demo: false,
    });
  });

  it('demo mode refuses a real database, even one where nobody has a password yet', async () => {
    const { dir, db } = dataFolder('real', false);
    // made with `countersign user create --admin`: no password until the link is used
    db.users.insertAccount({
      id: 'u1',
      ...person,
      email: 'ada@example.com',
      role: 'admin',
      passwordHash: null,
    });
    db.close();
    const { error } = await start({
      COUNTERSIGN_DEMO: 'true',
      COUNTERSIGN_DATA: dir,
      COUNTERSIGN_PORT: String(port),
    });
    expect(error).toBeInstanceOf(StartupError);
    expect((error as Error).message).toBe(
      `The server cannot start: COUNTERSIGN_DEMO is true, but the data in ${dir} is not the demo's sample data, and demo mode would let anyone act as anyone in it. Set COUNTERSIGN_DEMO=false to run it as a real instance, or point COUNTERSIGN_DATA at another folder for the demo.`,
    );
  });

  it('demo mode makes no database of its own', async () => {
    const dir = path.join(root, 'empty');
    const { error } = await start({
      COUNTERSIGN_DEMO: 'true',
      COUNTERSIGN_DATA: dir,
      COUNTERSIGN_PORT: String(port),
    });
    expect((error as Error).message).toBe(
      `The server cannot start: COUNTERSIGN_DEMO is true, but there is no demo data in ${dir} yet: \`npm run demo\` seeds it and starts the demo.`,
    );
    expect(existsSync(path.join(dir, DATABASE_FILE))).toBe(false);
  });

  it('a real instance refuses the demo’s sample data', async () => {
    const { dir, db } = dataFolder('demo-as-real', true);
    db.users.insertSample({ id: 'priya', ...person });
    db.close();
    const { error } = await start({ COUNTERSIGN_DATA: dir, COUNTERSIGN_PORT: String(port) });
    expect((error as Error).message).toBe(
      `The server cannot start: The data in ${dir} is the demo's sample data, which never runs as a real instance. Set COUNTERSIGN_DEMO=true to run the demo, or point COUNTERSIGN_DATA at another folder to start a real instance.`,
    );
  });

  it('a real instance ends every session and token of anyone without a password', async () => {
    const { dir, db } = dataFolder('leftovers', false);
    db.users.insertAccount({
      id: 'u1',
      ...person,
      email: 'ada@example.com',
      role: 'admin',
      passwordHash: null,
    });
    db.sessions.insert({ userId: 'u1', tokenHash: 'h1', device: '', address: '' });
    db.apiTokens.insert({
      userId: 'u1',
      name: 'left',
      scope: 'write',
      expiresAt: null,
      secretHash: 'h2',
    });
    db.close();
    const lines = await runUntilStarted({ COUNTERSIGN_DATA: dir });
    expect(lines.find((l) => l.level === 'warn')).toMatchObject({
      message: 'Ended the sessions and API tokens of people without a password',
      sessions: 1,
      tokens: 1,
    });
    const after = Db.open(path.join(dir, DATABASE_FILE));
    expect([after.sessions.ofUser('u1').length, after.apiTokens.ofUser('u1').length]).toEqual([
      0, 0,
    ]);
    after.close();
  });
});
