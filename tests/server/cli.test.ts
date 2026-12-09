/**
 * The operator commands of src/server/cli.ts, run in-process against a data
 * folder of their own, with what they print kept.
 */
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterAll, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';
import { completePasswordReset } from '../../src/server/auth/accounts';
import { migrateCommand, type Output, userCommand } from '../../src/server/cli';
import { Db } from '../../src/server/db';
import { openIdentity } from '../../src/server/services';

let root: string;
let printed: { out: string[]; err: string[] };
const io: Output = {
  out: (line) => printed.out.push(line),
  err: (line) => printed.err.push(line),
};

beforeAll(() => {
  root = mkdtempSync(path.join(tmpdir(), 'countersign-cli-'));
  vi.stubEnv('COUNTERSIGN_DATA', root);
  vi.stubEnv('COUNTERSIGN_BASE_URL', 'https://countersign.example.com');
  vi.stubEnv('COUNTERSIGN_DEMO', 'false');
});

afterAll(() => {
  vi.unstubAllEnvs();
  rmSync(root, { recursive: true, force: true });
});

beforeEach(() => {
  printed = { out: [], err: [] };
});

/** Look at the database the commands wrote. */
function withDb<T>(look: (db: Db) => T): T {
  const db = Db.open(path.join(root, 'countersign.db'));
  try {
    return look(db);
  } finally {
    db.close();
  }
}

describe('countersign migrate', () => {
  it('applies every migration once, and says so', async () => {
    expect(await migrateCommand([], io)).toBe(0);
    expect(printed.out).toEqual(['Applied migrations 1, 2, 3. The database is up to date.']);
    printed.out = [];
    expect(await migrateCommand([], io)).toBe(0);
    expect(printed.out).toEqual(['The database is already up to date.']);
  });
});

describe('countersign user', () => {
  it('creates an account and prints a link to choose its password', async () => {
    expect(await userCommand(['create', 'Ada@Example.com', 'Ada Admin', '--admin'], io)).toBe(0);
    expect(printed.out[0]).toBe(
      'Created admin ada@example.com. Send them this link to choose a password (it works once, for 24 hours):',
    );
    expect(printed.out[1]).toMatch(
      /^https:\/\/countersign\.example\.com\/reset-password#[\w-]{43}$/,
    );
    const account = withDb((db) => db.users.byEmail('ada@example.com'));
    expect(account).toMatchObject({ name: 'Ada Admin', role: 'admin', initials: 'AA' });
    // the link works: it sets the first password
    const token = printed.out[1].split('#')[1];
    const database = Db.open(path.join(root, 'countersign.db'));
    const identity = openIdentity(database, { sessionIdleMs: 1, sessionMaxMs: 1, demo: false });
    await completePasswordReset(
      identity,
      { token, password: 'a chosen password' },
      { address: '', device: '' },
    );
    database.close();
    expect(withDb((db) => db.users.passwordHash(String(account?.id)))).toMatch(/^scrypt\$/);
  });

  it('refuses an address that has an account, and arguments it cannot use', async () => {
    expect(await userCommand(['create', 'ada@example.com', 'Ada Again'], io)).toBe(1);
    expect(printed.err).toEqual(['There is already an account with this email address.']);
    expect(await userCommand(['create', 'not-an-address', 'Someone'], io)).toBe(2);
    expect(printed.err.at(-1)).toBe('The address must be an email address.');
    expect(await userCommand(['create', 'only@example.com'], io)).toBe(2);
    expect(await userCommand(['create', 'b@example.com', 'B', '--root'], io)).toBe(2);
    expect(await userCommand(['launch'], io)).toBe(2);
  });

  it('lists accounts, changes a role, and makes reset links', async () => {
    await userCommand(['create', 'ben@example.com', 'Ben Okafor'], io);
    printed.out = [];
    expect(await userCommand(['list'], io)).toBe(0);
    expect(printed.out.map((line) => line.split('\t').slice(1))).toEqual([
      ['ada@example.com', 'admin', 'password set', 'Ada Admin'],
      ['ben@example.com', 'member', 'no password', 'Ben Okafor'],
    ]);
    expect(await userCommand(['set-role', 'ben@example.com', 'admin'], io)).toBe(0);
    expect(printed.out.at(-1)).toBe('ben@example.com is now an administrator.');
    expect(await userCommand(['set-role', 'ben@example.com', 'owner'], io)).toBe(2);
    expect(await userCommand(['set-role', 'nobody@example.com', 'member'], io)).toBe(1);
    expect(printed.err.at(-1)).toBe('There is no account with the address nobody@example.com.');
    expect(await userCommand(['reset-password', 'ben@example.com'], io)).toBe(0);
    expect(printed.out.at(-1)).toMatch(/\/reset-password#[\w-]{43}$/);
  });

  it('makes no accounts in the demo', async () => {
    vi.stubEnv('COUNTERSIGN_DEMO', 'true');
    try {
      expect(await userCommand(['create', 'demo@example.com', 'Demo'], io)).toBe(1);
      expect(printed.err).toEqual([
        'The demo has no accounts: unset COUNTERSIGN_DEMO to manage them.',
      ]);
    } finally {
      vi.stubEnv('COUNTERSIGN_DEMO', 'false');
    }
  });

  it('stops on a setting it cannot use, naming it', async () => {
    vi.stubEnv('COUNTERSIGN_PORT', 'many');
    try {
      expect(await userCommand(['list'], io)).toBe(1);
      expect(printed.err[0]).toMatch(/COUNTERSIGN_PORT must be a port number/);
    } finally {
      vi.stubEnv('COUNTERSIGN_PORT', '4300');
    }
  });
});
