/**
 * Upgrading the database in place. Migrations are numbered, applied in order
 * at startup, each in its own transaction, and recorded in
 * `schema_migrations`; they only ever move forward. A database from the proof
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
}

/** The `user_version` the proof of concept gave the schema that migration 1 adopts. */
const ADOPTED_USER_VERSION = 2;

/** The database cannot be opened by this version of the server; the message says why and what to do. */
export class DatabaseVersionError extends Error {
  override name = 'DatabaseVersionError';
}

function hasTable(sql: Connection, name: string): boolean {
  return !!sql.get("SELECT 1 AS found FROM sqlite_master WHERE type = 'table' AND name = ?", name);
}

/** Apply every migration the database has not had yet; returns the versions applied. */
export function migrate(sql: Connection, migrations: readonly Migration[]): number[] {
  if (!hasTable(sql, 'schema_migrations') && hasTable(sql, 'users')) {
    const userVersion = sql.scalar('PRAGMA user_version');
    if (userVersion !== ADOPTED_USER_VERSION)
      throw new DatabaseVersionError(
        `This database was made by an early preview (schema ${userVersion}) that cannot be upgraded. Move the data folder aside and start with a new one.`,
      );
  }
  sql.exec(
    'CREATE TABLE IF NOT EXISTS schema_migrations (version INTEGER PRIMARY KEY, name TEXT NOT NULL, applied_at TEXT NOT NULL)',
  );
  const applied = new Set(
    sql.all<{ version: number }>('SELECT version FROM schema_migrations').map((m) => m.version),
  );
  const newest = Math.max(0, ...migrations.map((m) => m.version));
  const unknown = [...applied].filter((version) => version > newest);
  if (unknown.length)
    throw new DatabaseVersionError(
      `This database was upgraded by a newer version of Countersign (migration ${Math.max(...unknown)}; this version knows up to ${newest}). Run that version, or restore a backup made before the upgrade.`,
    );
  const done: number[] = [];
  const inOrder = [...migrations];
  inOrder.sort((a, b) => a.version - b.version);
  for (const migration of inOrder) {
    if (applied.has(migration.version)) continue;
    try {
      sql.tx(() => {
        sql.exec(migration.up);
        sql.run(
          'INSERT INTO schema_migrations (version, name, applied_at) VALUES (?, ?, ?)',
          migration.version,
          migration.name,
          new Date().toISOString(),
        );
      });
    } catch (e) {
      throw new Error(
        `Migration ${migration.version} (${migration.name}) failed; nothing of it was applied.`,
        {
          cause: e,
        },
      );
    }
    done.push(migration.version);
  }
  return done;
}
