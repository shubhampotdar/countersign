/**
 * The operator commands of src/server/cli.ts, run in-process against a data
 * folder of their own, with what they print kept.
 */
import { existsSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterAll, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';
import { completePasswordReset } from '../../src/server/auth/accounts';
import { migrateCommand, type Output, userCommand } from '../../src/server/cli';
import { Db } from '../../src/server/db';
import { MIGRATIONS } from '../../src/server/db/migrations';
import { makeDemoDatabase } from '../../src/server/demo/data';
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
    expect(printed.out).toEqual([
      `Applied migrations ${MIGRATIONS.map((m) => m.version).join(', ')}. The database is up to date.`,
    ]);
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
    expect(printed.err.at(-1)).toBe('The role must be one of: admin, member.');
    expect(await userCommand(['set-role', 'nobody@example.com', 'member'], io)).toBe(1);
    expect(printed.err.at(-1)).toBe('There is no account with the address nobody@example.com.');
    expect(await userCommand(['reset-password', 'ben@example.com'], io)).toBe(0);
    expect(printed.out.at(-1)).toMatch(/\/reset-password#[\w-]{43}$/);
  });

  it('never demotes the last administrator', async () => {
    expect(await userCommand(['set-role', 'ben@example.com', 'member'], io)).toBe(0);
    printed.err = [];
    expect(await userCommand(['set-role', 'ada@example.com', 'member'], io)).toBe(1);
    expect(printed.err).toEqual([
      'ada@example.com is the only administrator. Make someone else an administrator first.',
    ]);
    expect(withDb((db) => db.users.countAdmins())).toBe(1);
  });

  it('ends an account’s sessions and tokens at once, with sign-out and with a reset', async () => {
    const id = String(withDb((db) => db.users.byEmail('ada@example.com')?.id));
    const access = (): number[] =>
      withDb((db) => [db.sessions.ofUser(id).length, db.apiTokens.ofUser(id).length]);
    const give = (): void =>
      withDb((db) => {
        db.sessions.insert({ userId: id, tokenHash: `s${Math.random()}`, device: '', address: '' });
        db.apiTokens.insert({
          userId: id,
          name: 'script',
          scope: 'write',
          expiresAt: null,
          secretHash: `t${Math.random()}`,
        });
      });
    give();
    expect(access()).toEqual([1, 1]);
    printed.out = [];
    expect(await userCommand(['sign-out', 'ada@example.com'], io)).toBe(0);
    expect(printed.out).toEqual(['Ended 1 session and 1 API token of ada@example.com.']);
    expect(access()).toEqual([0, 0]);
    give();
    printed.out = [];
    expect(await userCommand(['reset-password', 'ada@example.com'], io)).toBe(0);
    expect(printed.out[0]).toBe(
      'Ended 1 session and 1 API token of ada@example.com. A link for them to choose a new password (it works once, for 24 hours):',
    );
    expect(access()).toEqual([0, 0]);
  });

  it('manages no accounts in the demo, whatever the command', async () => {
    vi.stubEnv('COUNTERSIGN_DEMO', 'true');
    try {
      for (const argv of [['create', 'demo@example.com', 'Demo'], ['list']]) {
        printed.err = [];
        expect(await userCommand(argv, io)).toBe(1);
        expect(printed.err).toEqual([
          'The demo has no accounts: these commands work on a real instance, with COUNTERSIGN_DEMO unset.',
        ]);
      }
    } finally {
      vi.stubEnv('COUNTERSIGN_DEMO', 'false');
    }
  });

  it('never creates a database: a mistyped data folder is named, not made', async () => {
    const mistyped = path.join(root, 'no-such-folder');
    vi.stubEnv('COUNTERSIGN_DATA', mistyped);
    try {
      for (const argv of [['list'], ['set-role', 'ada@example.com', 'member']]) {
        printed.err = [];
        expect(await userCommand(argv, io)).toBe(1);
        expect(printed.err).toEqual([
          `There is no database in ${mistyped}. Check COUNTERSIGN_DATA; \`countersign migrate\` or \`countersign serve\` makes a new one.`,
        ]);
      }
      expect(existsSync(mistyped)).toBe(false);
    } finally {
      vi.stubEnv('COUNTERSIGN_DATA', root);
    }
  });

  it('refuses the demo’s sample data outside the demo, naming the folder', async () => {
    const demoData = mkdtempSync(path.join(root, 'demo-'));
    const db = Db.open(path.join(demoData, 'countersign.db'));
    makeDemoDatabase(db);
    db.close();
    vi.stubEnv('COUNTERSIGN_DATA', demoData);
    try {
      expect(await userCommand(['create', 'eve@example.com', 'Eve', '--admin'], io)).toBe(1);
      expect(printed.err[0]).toBe(
        `The data cannot be opened: The data in ${demoData} is the demo's sample data, which never runs as a real instance. Set COUNTERSIGN_DEMO=true to run the demo, or point COUNTERSIGN_DATA at another folder to start a real instance.`,
      );
    } finally {
      vi.stubEnv('COUNTERSIGN_DATA', root);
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
