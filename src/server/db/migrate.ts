/**
 * Upgrading the database in place. Migrations are numbered 1 to n, applied
 * in order at startup, each in its own BEGIN IMMEDIATE transaction (so two
 * processes opening one data folder take turns), and recorded by number and
 * name in `schema_migrations`; they only ever move forward. A database from the proof
 * of concept has no `schema_migrations` table: migration 1 is its schema
 * exactly (every statement `IF NOT EXISTS`), so it is adopted as it is and
 * upgraded from there.
 */
import type { Connection } from './connection';

export interface Migration {
  version: number;
  /** a few words, kept in schema_migrations */
  name: string;
  /** SQL statements, run in one transaction */
  up: string;
  /**
   * 'off' for a migration that rebuilds a table (create, copy, drop, rename),
   * which is how SQLite changes a CHECK or a column. Foreign keys are off while
   * it runs and checked before it commits.
   */
  foreignKeys?: 'off';
}

/** The `user_version` the proof of concept gave the schema that migration 1 adopts. */
const ADOPTED_USER_VERSION = 2;

/** The database cannot be opened by this version of the server; the message says why and what to do. */
export class DatabaseVersionError extends Error {
  override name = 'DatabaseVersionError';
}

/** A migration failed and was rolled back; `cause` is what SQLite said. */
export class MigrationError extends Error {
  override name = 'MigrationError';
}

function hasTable(sql: Connection, name: string): boolean {
  return !!sql.get("SELECT 1 AS found FROM sqlite_master WHERE type = 'table' AND name = ?", name);
}

/** Migrations are numbered 1 to n, each once: a gap or a repeat is a mistake in the code. */
function checkNumbering(migrations: readonly Migration[]): void {
  migrations.forEach((m, i) => {
    if (m.version !== i + 1)
      throw new Error(
        `Migrations must be numbered 1 to ${migrations.length} in order; number ${i + 1} is ${m.version}.`,
      );
  });
}

interface Recorded {
  version: number;
  name: string;
}

function recorded(sql: Connection): Recorded[] {
  return sql.all<Recorded>('SELECT version, name FROM schema_migrations ORDER BY version');
}

/** Refuse a database upgraded by a newer server, or by a build whose migrations differ from these. */
function checkRecorded(applied: readonly Recorded[], migrations: readonly Migration[]): void {
  const newest = migrations.length;
  const unknown = applied.filter((m) => m.version > newest);
  if (unknown.length)
    throw new DatabaseVersionError(
      `This database was upgraded by a newer version of Countersign (migration ${Math.max(...unknown.map((m) => m.version))}; this version knows up to ${newest}). Run that version, or restore a backup made before the upgrade.`,
    );
  for (const m of applied) {
    const known = migrations[m.version - 1];
    if (known && known.name !== m.name)
      throw new DatabaseVersionError(
        `This database's migration ${m.version} was recorded as “${m.name}”, but this version of Countersign knows it as “${known.name}”. It was upgraded by a different build; run that build, or restore a backup made before the upgrade.`,
      );
  }
}

/**
 * Apply one migration if no other process has. It runs under BEGIN IMMEDIATE,
 * so two servers opening one data folder take turns, and the second finds it
 * recorded. Returns whether this call applied it.
 */
function applyOne(sql: Connection, migration: Migration): boolean {
  const rebuild = migration.foreignKeys === 'off';
  // the pragma does nothing inside a transaction
  if (rebuild) sql.exec('PRAGMA foreign_keys = OFF');
  try {
    return sql.immediate(() => {
      const applied = recorded(sql);
      if (applied.some((m) => m.version === migration.version)) return false;
      sql.exec(migration.up);
      if (rebuild) {
        const broken = sql.all<{ table: string }>('PRAGMA foreign_key_check');
        if (broken.length)
          throw new Error(
            `it would leave ${broken.length} row${broken.length === 1 ? '' : 's'} of ${broken[0].table} pointing at nothing`,
          );
      }
      sql.run(
        'INSERT INTO schema_migrations (version, name, applied_at) VALUES (?, ?, ?)',
        migration.version,
        migration.name,
        new Date().toISOString(),
      );
      return true;
    });
  } catch (e) {
    throw new MigrationError(
      `Migration ${migration.version} (${migration.name}) failed; nothing of it was applied.`,
      { cause: e },
    );
  } finally {
    if (rebuild) sql.exec('PRAGMA foreign_keys = ON');
  }
}

/** Apply every migration the database has not had yet; returns the versions this call applied. */
export function migrate(sql: Connection, migrations: readonly Migration[]): number[] {
  checkNumbering(migrations);
  if (!hasTable(sql, 'schema_migrations') && hasTable(sql, 'users')) {
    const userVersion = sql.scalar('PRAGMA user_version');
    if (userVersion !== ADOPTED_USER_VERSION)
      throw new DatabaseVersionError(
        `This database was made by an early preview (schema ${userVersion}) that cannot be upgraded. Move the data folder aside and start with a new one.`,
      );
  }
  sql.immediate(() =>
    sql.exec(
      'CREATE TABLE IF NOT EXISTS schema_migrations (version INTEGER PRIMARY KEY, name TEXT NOT NULL, applied_at TEXT NOT NULL)',
    ),
  );
  checkRecorded(recorded(sql), migrations);
  return migrations.filter((migration) => applyOne(sql, migration)).map((m) => m.version);
}
