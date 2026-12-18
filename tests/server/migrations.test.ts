/**
 * The database upgrades itself in place, one recorded migration at a time:
 * a new database gets every migration, a database from the proof of concept
 * is adopted as it is, a failed migration leaves nothing behind, and a
 * database from a newer server is refused rather than damaged.
 */
import { spawn } from 'node:child_process';
import { mkdtempSync, readdirSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { Db } from '../../src/server/db';
import { Connection } from '../../src/server/db/connection';
import { DatabaseVersionError, migrate, type Migration } from '../../src/server/db/migrate';
import { MIGRATIONS } from '../../src/server/db/migrations';
import { initial } from '../../src/server/db/migrations/001-initial';

const folders: string[] = [];
afterEach(() => {
  for (const folder of folders.splice(0)) rmSync(folder, { recursive: true, force: true });
});

function databaseFile(): string {
  const folder = mkdtempSync(path.join(tmpdir(), 'countersign-migrations-'));
  folders.push(folder);
  return path.join(folder, 'countersign.db');
}

function recorded(sql: Connection): number[] {
  return sql
    .all<{ version: number }>('SELECT version FROM schema_migrations ORDER BY version')
    .map((m) => m.version);
}

function tableExists(sql: Connection, name: string): boolean {
  return !!sql.get("SELECT 1 AS found FROM sqlite_master WHERE type = 'table' AND name = ?", name);
}

/** A database as the proof of concept left it: its schema, user_version 2, and some data. */
function proofOfConceptDatabase(file: string): void {
  const sql = new Connection(file);
  sql.exec(initial.up);
  sql.exec('PRAGMA user_version = 2');
  sql.run(
    "INSERT INTO users (id, name, title, team, initials, color) VALUES ('ana', 'Ana', 'Analyst', 'Deals', 'A', '#000')",
  );
  sql.close();
}

const people: Migration = {
  version: 1,
  name: 'people',
  up: `
    CREATE TABLE users (id TEXT PRIMARY KEY, role TEXT NOT NULL CHECK (role IN ('admin', 'member')));
    CREATE TABLE sessions (id INTEGER PRIMARY KEY, user_id TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE);
    CREATE TABLE reviews (id INTEGER PRIMARY KEY, user_id TEXT NOT NULL REFERENCES users(id));`,
};
const rebuild = (copy: string): Migration => ({
  version: 2,
  name: 'a third instance role',
  foreignKeys: 'off',
  up: `
    CREATE TABLE users_new (id TEXT PRIMARY KEY, role TEXT NOT NULL CHECK (role IN ('admin', 'member', 'auditor')));
    INSERT INTO users_new ${copy};
    DROP TABLE users;
    ALTER TABLE users_new RENAME TO users;`,
});

/** A database of people, with sessions and reviews pointing at them. */
function seeded(): Connection {
  const sql = new Connection(databaseFile());
  migrate(sql, [people]);
  sql.exec(
    "INSERT INTO users VALUES ('priya', 'admin'); INSERT INTO sessions (user_id) VALUES ('priya'), ('priya'); INSERT INTO reviews (user_id) VALUES ('priya');",
  );
  return sql;
}

/** a merge decision as a merge keeps it */
const one = (conflict: string, choice: string): string => JSON.stringify({ id: conflict, choice });
/** a decision kept before deciders' names were */
const by = (id: string, decidedBy: string): string =>
  JSON.stringify({ id, choice: 'main', decidedBy });

describe('migrations', () => {
  it('gives a new database every migration, and a second start applies none', () => {
    const file = databaseFile();
    const sql = new Connection(file);
    expect(migrate(sql, MIGRATIONS)).toEqual(MIGRATIONS.map((m) => m.version));
    expect(migrate(sql, MIGRATIONS)).toEqual([]);
    expect(recorded(sql)).toEqual(MIGRATIONS.map((m) => m.version));
    sql.close();
    // and opening it as the server does finds nothing to do
    const db = Db.open(file);
    expect(db.users.all()).toEqual([]);
    db.close();
  });

  it('adopts a database made by the proof of concept, keeping its data', () => {
    const file = databaseFile();
    proofOfConceptDatabase(file);
    const db = Db.open(file);
    expect(db.users.get('ana')?.name).toBe('Ana');
    db.close();
    const sql = new Connection(file);
    expect(recorded(sql)).toEqual(MIGRATIONS.map((m) => m.version));
    sql.close();
  });

  it('gives the people of an older database a profile without an account', () => {
    const file = databaseFile();
    proofOfConceptDatabase(file);
    const db = Db.open(file);
    expect(db.users.account('ana')).toMatchObject({ email: null, role: 'member' });
    expect(db.users.account('ana')?.createdAt).toMatch(/^\d{4}-\d\d-\d\dT/);
    expect(db.users.passwordHash('ana')).toBeNull();
    // so the first administrator is still to be made
    expect(db.users.countAccounts()).toBe(0);
    db.close();
  });

  it('refuses a database from an early preview it cannot upgrade', () => {
    const file = databaseFile();
    proofOfConceptDatabase(file);
    const sql = new Connection(file);
    sql.exec('PRAGMA user_version = 1');
    sql.close();
    expect(() => Db.open(file)).toThrow(DatabaseVersionError);
  });

  it('applies nothing of a migration that fails, and says which one', () => {
    const sql = new Connection(databaseFile());
    const broken: Migration = {
      version: 2,
      name: 'broken',
      up: 'CREATE TABLE half_done (x INTEGER); INSERT INTO no_such_table VALUES (1);',
    };
    expect(() => migrate(sql, [initial, broken])).toThrow(
      'Migration 2 (broken) failed; nothing of it was applied.',
    );
    expect(tableExists(sql, 'half_done')).toBe(false);
    expect(recorded(sql)).toEqual([1]);
    sql.close();
  });

  it('refuses a database a newer version has upgraded', () => {
    const file = databaseFile();
    const sql = new Connection(file);
    migrate(sql, MIGRATIONS);
    sql.run(
      "INSERT INTO schema_migrations (version, name, applied_at) VALUES (999, 'from the future', '2030-01-01T00:00:00.000Z')",
    );
    sql.close();
    expect(() => Db.open(file)).toThrow(
      /upgraded by a newer version of Countersign \(migration 999/,
    );
  });

  it('opens one new data folder from several processes at once', async () => {
    const file = databaseFile();
    const at = String(Date.now() + 1500);
    const script = path.resolve('tests/server/fixtures/open-database.ts');
    const outputs = await Promise.all(
      Array.from(
        { length: 4 },
        () =>
          new Promise<string>((resolve) => {
            const child = spawn(
              process.execPath,
              ['--disable-warning=ExperimentalWarning', '--import', 'tsx', script, file, at],
              { cwd: process.cwd() },
            );
            let out = '';
            child.stdout.on('data', (b: Buffer) => (out += b.toString()));
            child.stderr.on('data', (b: Buffer) => (out += b.toString()));
            child.on('close', () => resolve(out.trim()));
          }),
      ),
    );
    expect(outputs).toEqual(['OK', 'OK', 'OK', 'OK']);
    const sql = new Connection(file);
    expect(recorded(sql)).toEqual(MIGRATIONS.map((m) => m.version));
    sql.close();
  }, 20_000);

  it('never gives an id the audit log can name to another row', () => {
    const db = Db.open(':memory:');
    db.users.insertAccount({
      id: 'u1',
      name: 'Ada',
      title: '',
      team: '',
      initials: 'A',
      color: '#000',
      email: 'ada@example.com',
      role: 'admin',
      passwordHash: null,
    });
    const session = (): number =>
      db.sessions.insert({
        userId: 'u1',
        tokenHash: String(Math.random()),
        device: '',
        address: '',
      });
    const token = (): number =>
      db.apiTokens.insert({
        userId: 'u1',
        name: 't',
        scope: 'read',
        expiresAt: null,
        secretHash: String(Math.random()),
      });
    const first = [session(), token()];
    db.sessions.deleteAllOf('u1', null);
    db.apiTokens.deleteAllOf('u1');
    expect([session(), token()]).toEqual(first.map((id) => id + 1));
    db.close();
  });

  it('lets nothing delete from a table whose integer ids could then be given again', () => {
    // SQLite gives a deleted row's id again unless the table is AUTOINCREMENT; tables nothing deletes
    // from never do. Those the audit log never names may do either, and so may tables without an
    // integer id (workspace_members, named by workspace and person).
    const NOT_NAMED = new Set(['key_outputs', 'cr_reviewers', 'diff_summaries']);
    const sql = new Connection(databaseFile());
    migrate(sql, MIGRATIONS);
    const withIds = sql
      .all<{ name: string; sql: string }>(
        "SELECT name, sql FROM sqlite_master WHERE type = 'table'",
      )
      .filter((t) => /\bid INTEGER PRIMARY KEY\b/.test(t.sql));
    const reused = withIds.filter((t) => !/AUTOINCREMENT/.test(t.sql)).map((t) => t.name);
    sql.close();
    const tables = path.resolve('src/server/db/tables');
    const deleted = new Set(
      readdirSync(tables).flatMap((file) =>
        [...readFileSync(path.join(tables, file), 'utf8').matchAll(/DELETE\s+FROM\s+(\w+)/gi)].map(
          (m) => m[1],
        ),
      ),
    );
    expect(reused.filter((name) => deleted.has(name) && !NOT_NAMED.has(name))).toEqual([]);
    expect(
      [...deleted]
        .filter((name) => withIds.some((t) => t.name === name))
        .filter((name) => !reused.includes(name) && !NOT_NAMED.has(name))
        .toSorted(),
    ).toEqual([
      'api_tokens',
      'email_outbox',
      'invitations',
      'notifications',
      'password_resets',
      'sessions',
      'webhook_deliveries',
      'webhooks',
    ]);
  });

  it('gives people with the old teal the darker one, and leaves every other colour as it was', () => {
    // white initials on #0d9488 were 3.74:1, under the 4.5:1 text needs; #0f766e is 5.47:1
    const sql = new Connection(databaseFile());
    const before = MIGRATIONS.findIndex((m) => m.name === 'a darker teal');
    expect(before).toBeGreaterThan(0);
    migrate(sql, MIGRATIONS.slice(0, before));
    const colored = [
      ['teal', '#0d9488'],
      ['blue', '#2563eb'],
      ['shouty', '#0D9488'],
      ['chosen', '#0d9489'],
    ];
    for (const [id, color] of colored)
      sql.exec(
        `INSERT INTO users (id, name, title, team, initials, color) VALUES ('${id}', '${id}', '', '', 'X', '${color}')`,
      );
    migrate(sql, MIGRATIONS);
    const colors = sql.all<{ id: string; color: string }>(
      'SELECT id, color FROM users ORDER BY id',
    );
    expect(Object.fromEntries(colors.map((row) => [row.id, row.color]))).toEqual({
      teal: '#0f766e',
      blue: '#2563eb',
      shouty: '#0D9488',
      chosen: '#0d9489',
    });
    sql.close();
  });

  it('copies each decision of a merge by conflict, passing over lists it cannot read', () => {
    const sql = new Connection(databaseFile());
    const before = MIGRATIONS.findIndex((m) => m.name === 'decisions by conflict');
    expect(before).toBeGreaterThan(0);
    migrate(sql, MIGRATIONS.slice(0, before));
    // merges as an older database may hold them, without the rows they point at
    sql.exec('PRAGMA foreign_keys = OFF');
    const columns = sql.all<{ name: string; notnull: number; type: string }>(
      "SELECT name, \"notnull\", type FROM pragma_table_info('merges') WHERE name != 'id'",
    );
    const merge = (id: number, ok: number, decisions: string): void => {
      const values: Record<string, string | number> = { id, ok, decisions };
      const named = columns.filter((c) => c.notnull || c.name in values);
      sql.run(
        `INSERT INTO merges (id, ${named.map((c) => c.name).join(', ')}) VALUES (?, ${named.map(() => '?').join(', ')})`,
        id,
        ...named.map((c) => (c.name in values ? values[c.name] : c.type === 'INTEGER' ? 1 : '')),
      );
    };
    merge(1, 1, `[${one('a', 'main')},${one('b', 'branch')},${one('a', 'base')}]`);
    merge(2, 1, 'not json');
    merge(3, 1, '{"id":"x"}');
    merge(4, 1, `[1,"text",null,[${one('n', 'main')}],{"choice":"main"},${one('c', 'keep')}]`);
    merge(5, 0, `[${one('r', 'main')}]`);
    merge(6, 0, 'not json');
    sql.exec('PRAGMA foreign_keys = ON');
    migrate(sql, MIGRATIONS);
    const rows = sql.all<{ merge: number; conflict: string; decision: string }>(
      'SELECT merge_id AS merge, conflict_id AS conflict, decision FROM merge_decisions ORDER BY merge_id, conflict_id',
    );
    expect(rows).toEqual([
      { merge: 1, conflict: 'a', decision: one('a', 'main') },
      { merge: 1, conflict: 'b', decision: one('b', 'branch') },
      { merge: 4, conflict: 'c', decision: one('c', 'keep') },
    ]);
    sql.close();
  });

  it('keeps with each decision kept before it the name and title its decider had', () => {
    const sql = new Connection(databaseFile());
    const before = MIGRATIONS.findIndex((m) => m.name === 'deciders as they were');
    expect(before).toBeGreaterThan(0);
    migrate(sql, MIGRATIONS.slice(0, before));
    sql.exec('PRAGMA foreign_keys = OFF');
    sql.run(
      "INSERT INTO users (id, name, title, team, initials, color) VALUES ('vera', 'Vera', 'VP', '', 'V', '#000')",
    );
    const columns = sql.all<{ name: string; notnull: number; type: string }>(
      "SELECT name, \"notnull\", type FROM pragma_table_info('merges') WHERE name != 'id'",
    );
    const merge = (id: number, decisions: string): void => {
      const values: Record<string, string | number> = { id, ok: 1, decisions };
      const named = columns.filter((c) => c.notnull || c.name in values);
      sql.run(
        `INSERT INTO merges (id, ${named.map((c) => c.name).join(', ')}) VALUES (?, ${named.map(() => '?').join(', ')})`,
        id,
        ...named.map((c) => (c.name in values ? values[c.name] : c.type === 'INTEGER' ? 1 : '')),
      );
    };
    const frozen = JSON.stringify({
      id: 'f',
      decidedBy: 'vera',
      decidedByName: 'V. then',
      decidedByTitle: 'then',
    });
    merge(
      1,
      `[${by('a', 'vera')},"text",3,null,true,false,2.5,[1,true],${by('b', 'gone')},${frozen}]`,
    );
    merge(2, 'not json');
    sql.run(
      "INSERT INTO merge_decisions (merge_id, conflict_id, decision) VALUES (1, 'a', ?), (1, 'b', ?), (1, 'f', ?)",
      by('a', 'vera'),
      by('b', 'gone'),
      frozen,
    );
    sql.exec('PRAGMA foreign_keys = ON');
    migrate(sql, MIGRATIONS);
    const named = { ...JSON.parse(by('a', 'vera')), decidedByName: 'Vera', decidedByTitle: 'VP' };
    const list = sql.all<{ decisions: string }>('SELECT decisions FROM merges ORDER BY id');
    // in order, the others as they were
    expect(JSON.parse(list[0].decisions)).toEqual([
      named,
      'text',
      3,
      null,
      // each entry keeps its type: true and false are not turned into 1 and 0
      true,
      false,
      2.5,
      [1, true],
      JSON.parse(by('b', 'gone')),
      JSON.parse(frozen),
    ]);
    expect(list[1].decisions).toBe('not json');
    const rows = sql.all<{ decision: string }>(
      'SELECT decision FROM merge_decisions ORDER BY conflict_id',
    );
    expect(rows.map((r) => JSON.parse(r.decision))).toEqual([
      named,
      JSON.parse(by('b', 'gone')),
      JSON.parse(frozen),
    ]);
    sql.close();
  });

  it('fills in who invited each account and who created each workspace from the audit log', () => {
    const sql = new Connection(databaseFile());
    const before = MIGRATIONS.findIndex(
      (m) => m.name === 'who invited each account and created each workspace',
    );
    expect(before).toBeGreaterThan(0);
    migrate(sql, MIGRATIONS.slice(0, before));
    for (const id of ['bob', 'carl', 'made'])
      sql.exec(
        `INSERT INTO users (id, name, title, team, initials, color) VALUES ('${id}', '${id}', '', '', 'X', '#000000')`,
      );
    const event = (actor: string, action: string, type: string, id: string, detail: object) =>
      sql.run(
        'INSERT INTO audit_events (at, actor_id, action, target_type, target_id, detail) VALUES (?,?,?,?,?,?)',
        '2026-01-01T00:00:00.000Z',
        actor,
        action,
        type,
        id,
        JSON.stringify(detail),
      );
    // carl accepted bob's invitation 7; an administrator made the other account
    event('carl', 'account-created', 'user', 'carl', { role: 'member', invitation: 7 });
    event('carl', 'invitation-accepted', 'invitation', '7', { invitedBy: 'bob' });
    event('root', 'account-created', 'user', 'made', { role: 'member' });
    // carl created one workspace; the other has no record of who did
    const ws = (name: string) =>
      sql.run(
        'INSERT INTO workspaces (name, description, required_approvals, require_checks, created_at) VALUES (?,?,1,1,?)',
        name,
        '',
        '2026-01-01T00:00:00.000Z',
      ).id;
    const carls = ws('Carl’s');
    const unrecorded = ws('Seeded');
    event('carl', 'workspace-created', 'workspace', String(carls), {});
    migrate(sql, MIGRATIONS);
    expect(sql.all('SELECT id, invited_by AS invitedBy FROM users ORDER BY id')).toEqual([
      { id: 'bob', invitedBy: null },
      { id: 'carl', invitedBy: 'bob' },
      { id: 'made', invitedBy: null },
    ]);
    expect(sql.all('SELECT id, created_by AS createdBy FROM workspaces ORDER BY id')).toEqual([
      { id: carls, createdBy: 'carl' },
      { id: unrecorded, createdBy: null },
    ]);
    sql.close();
  });

  it('numbers the migrations 1 to n, each once', () => {
    expect(MIGRATIONS.map((m) => m.version)).toEqual(MIGRATIONS.map((_, i) => i + 1));
  });

  it('refuses a database whose migration of a number had another name', () => {
    const file = databaseFile();
    const sql = new Connection(file);
    migrate(sql, MIGRATIONS);
    sql.run("UPDATE schema_migrations SET name = 'something else' WHERE version = 2");
    sql.close();
    expect(() => Db.open(file)).toThrow(
      /migration 2 was recorded as “something else”, but this version of Countersign knows it as “accounts, sample people, sessions, tokens, invitations and members”/,
    );
  });

  describe('rebuilding a table', () => {
    it('keeps the rows that point at it, with foreign keys off while it runs', () => {
      const sql = seeded();
      expect(migrate(sql, [people, rebuild('SELECT id, role FROM users')])).toEqual([2]);
      expect(
        ['users', 'sessions', 'reviews'].map((t) => sql.scalar(`SELECT COUNT(*) FROM ${t}`)),
      ).toEqual([1, 2, 1]);
      sql.run("INSERT INTO users VALUES ('audrey', 'auditor')");
      // and foreign keys are on again afterwards
      expect(sql.scalar('PRAGMA foreign_keys')).toBe(1);
      expect(() => sql.run("INSERT INTO sessions (user_id) VALUES ('nobody')")).toThrow();
      sql.close();
    });

    it('applies nothing when the rebuilt table leaves a reference to nothing', () => {
      const sql = seeded();
      expect(() =>
        migrate(sql, [people, rebuild("SELECT 'someone else', role FROM users")]),
      ).toThrow(/Migration 2 \(a third instance role\) failed; nothing of it was applied/);
      expect(sql.scalar("SELECT COUNT(*) FROM users WHERE id = 'priya'")).toBe(1);
      expect(recorded(sql)).toEqual([1]);
      expect(sql.scalar('PRAGMA foreign_keys')).toBe(1);
      sql.close();
    });
  });

  it('turns on WAL and foreign keys', () => {
    const sql = new Connection(databaseFile());
    expect(sql.get<{ journalMode: string }>('PRAGMA journal_mode')?.journalMode).toBe('wal');
    expect(sql.scalar('PRAGMA foreign_keys')).toBe(1);
    sql.close();
  });
});
