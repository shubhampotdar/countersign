/**
 * One SQLite database through Node's built-in `node:sqlite` (no native module
 * to build): WAL, so readers do not wait for the writer; foreign keys on; and
 * a busy timeout, so a backup or an operator command holding the lock makes a
 * write wait instead of fail. Only the table modules next to this file write
 * SQL; everything else calls them.
 */
import { mkdirSync } from 'node:fs';
import path from 'node:path';
import { DatabaseSync, type SQLInputValue, type StatementSync } from 'node:sqlite';

/** How long a statement waits for another connection's lock before it fails. */
const BUSY_TIMEOUT_MS = 5000;

export type SqlValue = SQLInputValue;

export class Connection {
  private readonly db: DatabaseSync;
  private readonly statements = new Map<string, StatementSync>();
  private depth = 0;

  /** `file` is a path, or `:memory:` for a database that lives only as long as this object. */
  constructor(file: string) {
    if (file !== ':memory:') mkdirSync(path.dirname(file), { recursive: true });
    this.db = new DatabaseSync(file);
    this.db.exec(
      `PRAGMA journal_mode = WAL; PRAGMA foreign_keys = ON; PRAGMA busy_timeout = ${BUSY_TIMEOUT_MS};`,
    );
  }

  private prepare(sql: string): StatementSync {
    let statement = this.statements.get(sql);
    if (!statement) {
      statement = this.db.prepare(sql);
      this.statements.set(sql, statement);
    }
    return statement;
  }

  /** Run SQL that returns nothing, possibly several statements (migrations). */
  exec(sql: string): void {
    this.db.exec(sql);
  }

  /** Every row of a query. `T` is the row type the caller declares; it is not checked. */
  all<T extends object>(sql: string, ...params: SqlValue[]): T[] {
    // node:sqlite returns objects without a prototype; spread them into plain ones
    return this.prepare(sql)
      .all(...params)
      .map((row) => ({ ...row }) as T);
  }

  /** The first row of a query, or undefined. */
  get<T extends object>(sql: string, ...params: SqlValue[]): T | undefined {
    const row = this.prepare(sql).get(...params);
    return row ? ({ ...row } as T) : undefined;
  }

  /** The single number an aggregate query returns (`COUNT(*)`, `COALESCE(MAX(x), 0)`). */
  scalar(sql: string, ...params: SqlValue[]): number {
    const row = this.prepare(sql).get(...params);
    const value = row ? Object.values(row)[0] : undefined;
    if (typeof value !== 'number') throw new Error(`Expected one number from: ${sql}`);
    return value;
  }

  /** Run a statement; `id` is the rowid of an inserted row. */
  run(sql: string, ...params: SqlValue[]): { id: number; changes: number } {
    const result = this.prepare(sql).run(...params);
    return { id: Number(result.lastInsertRowid), changes: Number(result.changes) };
  }

  /** Run `fn` in a transaction. A transaction started inside one joins it. */
  tx<T>(fn: () => T): T {
    if (this.depth > 0) return fn();
    this.db.exec('BEGIN');
    this.depth++;
    try {
      const out = fn();
      this.db.exec('COMMIT');
      return out;
    } catch (e) {
      this.db.exec('ROLLBACK');
      throw e;
    } finally {
      this.depth--;
    }
  }

  close(): void {
    this.statements.clear();
    this.db.close();
  }
}
