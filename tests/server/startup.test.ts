/**
 * Starting the server: a port that is taken, or a data folder that cannot be
 * one, stops it with a plain message naming the setting, never a stack and
 * never a line saying it is running.
 */
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { createServer, type Server } from 'node:net';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { createLogger } from '../../src/server/log';
import { MigrationError } from '../../src/server/db/migrate';
import { databaseProblem, serve, StartupError } from '../../src/server/serve';

let root: string;
let taken: Server;
let port = 0;

beforeAll(async () => {
  root = mkdtempSync(path.join(tmpdir(), 'countersign-startup-'));
  taken = createServer();
  await new Promise<void>((resolve) => taken.listen(0, '127.0.0.1', resolve));
  const address = taken.address();
  port = typeof address === 'object' && address ? address.port : 0;
});

afterAll(async () => {
  await new Promise<void>((resolve) => taken.close(() => resolve()));
  rmSync(root, { recursive: true, force: true });
});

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
