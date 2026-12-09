/**
 * The database upgrades itself in place, one recorded migration at a time:
 * a new database gets every migration, a database from the proof of concept
 * is adopted as it is, a failed migration leaves nothing behind, and a
 * database from a newer server is refused rather than damaged.
 */
import { mkdtempSync, rmSync } from 'node:fs';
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

  it('turns on WAL and foreign keys', () => {
    const sql = new Connection(databaseFile());
    expect(sql.get<{ journal_mode: string }>('PRAGMA journal_mode')?.journal_mode).toBe('wal');
    expect(sql.scalar('PRAGMA foreign_keys')).toBe(1);
    sql.close();
  });
});
