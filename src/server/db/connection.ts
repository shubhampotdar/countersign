/**
 * One SQLite database through Node's built-in `node:sqlite` (no native module
 * to build): WAL, so readers do not wait for the writer; foreign keys on; and
 * a busy timeout, so a backup or an operator command holding the lock makes a
 * write wait instead of fail. Only the table modules next to this file write
 * SQL; everything else calls them.
 *
 * Columns are named in snake_case, as SQL has them; rows leave here with
 * camelCase names (`draft_id` becomes `draftId`), the casing of the rest of the
 * code and of the API.
 */
import { mkdirSync } from 'node:fs';
import path from 'node:path';
import {
  DatabaseSync,
  type SQLInputValue,
  type SQLOutputValue,
  type StatementSync,
} from 'node:sqlite';

/** How long a statement waits for another connection's lock before it fails. */
const BUSY_TIMEOUT_MS = 5000;
/** SQLite's result code for "database is locked". */
const SQLITE_BUSY = 5;

/** Wait without returning to the event loop: opening a database is synchronous. */
function pause(ms: number): void {
  Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms);
}

export type SqlValue = SQLInputValue;

function camelCase(column: string): string {
  return column.replace(/_([a-z])/g, (_, letter: string) => letter.toUpperCase());
}

/** A row with camelCase names, as a plain object (node:sqlite's rows have no prototype). */
function toRecord(row: Record<string, SQLOutputValue>): Record<string, SQLOutputValue> {
  const record: Record<string, SQLOutputValue> = {};
  for (const [column, value] of Object.entries(row)) record[camelCase(column)] = value;
  return record;
}

export class Connection {
  private readonly db: DatabaseSync;
  private readonly statements = new Map<string, StatementSync>();
  private depth = 0;
  /** the open transaction took the write lock when it began */
  private holdsWriteLock = false;

  /** `file` is a path, or `:memory:` for a database that lives only as long as this object. */
  constructor(file: string) {
    if (file !== ':memory:') mkdirSync(path.dirname(file), { recursive: true });
    // the busy timeout is set as the file opens, so switching a new database to WAL
    // waits for another process opening it at the same moment instead of failing
    this.db = new DatabaseSync(file, { timeout: BUSY_TIMEOUT_MS });
    this.useWal();
    this.db.exec('PRAGMA foreign_keys = ON');
  }

  /**
   * Switch the file to WAL (it stays so). When several processes do this to a
   * new file at once, SQLite answers busy without waiting, to avoid a
   * deadlock; so try again until the busy timeout has passed.
   */
  private useWal(): void {
    const giveUpAt = Date.now() + BUSY_TIMEOUT_MS;
    for (;;) {
      try {
        this.db.exec('PRAGMA journal_mode = WAL');
        return;
      } catch (e) {
        if ((e as { errcode?: unknown }).errcode !== SQLITE_BUSY || Date.now() > giveUpAt) throw e;
        pause(10 + Math.random() * 40);
      }
    }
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
    return this.prepare(sql)
      .all(...params)
      .map((row) => toRecord(row) as T);
  }

  /** The first row of a query, or undefined. */
  get<T extends object>(sql: string, ...params: SqlValue[]): T | undefined {
    const row = this.prepare(sql).get(...params);
    return row ? (toRecord(row) as T) : undefined;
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
    return this.transaction('BEGIN', fn);
  }

  /**
   * Run `fn` in a transaction that takes the write lock at once, so another
   * process waits for it to finish instead of reading what it is about to change.
   * Inside one that took it too (a route's, api/route.ts), it joins that one;
   * inside one that did not, what it read first could already be stale.
   */
  immediate<T>(fn: () => T): T {
    if (this.depth > 0 && !this.holdsWriteLock)
      throw new Error('An immediate transaction cannot run inside a deferred one.');
    return this.transaction('BEGIN IMMEDIATE', fn);
  }

  private transaction<T>(begin: string, fn: () => T): T {
    if (this.depth > 0) return fn();
    this.db.exec(begin);
    this.holdsWriteLock = begin === 'BEGIN IMMEDIATE';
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
      this.holdsWriteLock = false;
    }
  }

  close(): void {
    this.statements.clear();
    this.db.close();
  }
}
