/**
 * Metadata store: SQLite via Node's built-in `node:sqlite` (no native build step).
 * File contents never live here, only content hashes (see storage/).
 */
import { DatabaseSync, type SQLInputValue } from 'node:sqlite';
import { mkdirSync } from 'node:fs';
import path from 'node:path';

export const DATA_DIR = process.env.COUNTERSIGN_DATA ?? path.resolve(process.cwd(), 'data');

const SCHEMA_VERSION = 2;

const SCHEMA = `
CREATE TABLE IF NOT EXISTS users (
  id TEXT PRIMARY KEY, name TEXT NOT NULL, title TEXT NOT NULL, team TEXT NOT NULL,
  initials TEXT NOT NULL, color TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS workspaces (
  id INTEGER PRIMARY KEY, name TEXT NOT NULL, description TEXT NOT NULL DEFAULT '',
  required_approvals INTEGER NOT NULL DEFAULT 1,
  require_checks INTEGER NOT NULL DEFAULT 1,
  dismiss_stale_approvals INTEGER NOT NULL DEFAULT 1,
  -- impact rule: a move of more than impact_bps in a percentage key output needs impact_approver
  impact_bps INTEGER,
  impact_approver TEXT REFERENCES users(id),
  created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS files (
  id INTEGER PRIMARY KEY, workspace_id INTEGER NOT NULL REFERENCES workspaces(id),
  name TEXT NOT NULL, kind TEXT NOT NULL CHECK (kind IN ('xlsx','docx')),
  created_by TEXT NOT NULL REFERENCES users(id), created_at TEXT NOT NULL,
  main_version_id INTEGER
);
CREATE TABLE IF NOT EXISTS drafts (
  id INTEGER PRIMARY KEY, file_id INTEGER NOT NULL REFERENCES files(id), name TEXT NOT NULL,
  created_by TEXT NOT NULL REFERENCES users(id), created_at TEXT NOT NULL,
  base_version_id INTEGER NOT NULL, head_version_id INTEGER NOT NULL,
  status TEXT NOT NULL DEFAULT 'active' CHECK (status IN ('active','merged','closed'))
);
CREATE TABLE IF NOT EXISTS versions (
  id INTEGER PRIMARY KEY, file_id INTEGER NOT NULL REFERENCES files(id),
  draft_id INTEGER REFERENCES drafts(id),
  number INTEGER NOT NULL,
  blob TEXT NOT NULL, size INTEGER NOT NULL,
  parent_id INTEGER, merge_parent_id INTEGER,
  message TEXT NOT NULL, author_id TEXT NOT NULL REFERENCES users(id), created_at TEXT NOT NULL,
  change_request_id INTEGER, source TEXT NOT NULL, original_name TEXT, tag TEXT,
  locked INTEGER NOT NULL DEFAULT 0, locked_by TEXT, locked_at TEXT,
  -- how the file was produced: upload | copy | patch | rebuild
  write_mode TEXT, notices TEXT
);
CREATE TABLE IF NOT EXISTS change_requests (
  id INTEGER PRIMARY KEY, number INTEGER NOT NULL, workspace_id INTEGER NOT NULL REFERENCES workspaces(id),
  file_id INTEGER NOT NULL REFERENCES files(id), draft_id INTEGER NOT NULL REFERENCES drafts(id),
  title TEXT NOT NULL, description TEXT NOT NULL DEFAULT '', author_id TEXT NOT NULL REFERENCES users(id),
  status TEXT NOT NULL DEFAULT 'open' CHECK (status IN ('open','merged','closed')),
  created_at TEXT NOT NULL, updated_at TEXT NOT NULL,
  merged_at TEXT, merged_by TEXT, merge_version_id INTEGER
);
CREATE TABLE IF NOT EXISTS cr_reviewers (
  cr_id INTEGER NOT NULL REFERENCES change_requests(id), user_id TEXT NOT NULL REFERENCES users(id),
  PRIMARY KEY (cr_id, user_id)
);
CREATE TABLE IF NOT EXISTS reviews (
  id INTEGER PRIMARY KEY, cr_id INTEGER NOT NULL REFERENCES change_requests(id),
  user_id TEXT NOT NULL REFERENCES users(id),
  state TEXT NOT NULL CHECK (state IN ('approved','changes_requested')),
  body TEXT NOT NULL DEFAULT '', version_id INTEGER NOT NULL, created_at TEXT NOT NULL,
  -- sha-256 of the exact file that was approved
  version_sha TEXT,
  dismissed INTEGER NOT NULL DEFAULT 0, dismissed_reason TEXT, dismissed_at TEXT
);
CREATE TABLE IF NOT EXISTS key_outputs (
  id INTEGER PRIMARY KEY, file_id INTEGER NOT NULL REFERENCES files(id), label TEXT NOT NULL,
  sheet TEXT NOT NULL, r INTEGER NOT NULL, c INTEGER NOT NULL,
  -- the version whose coordinates sheet/r/c refer to (re-anchored on every merge)
  version_id INTEGER NOT NULL, position INTEGER NOT NULL DEFAULT 0,
  created_by TEXT NOT NULL, created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS merges (
  id INTEGER PRIMARY KEY, cr_id INTEGER NOT NULL REFERENCES change_requests(id),
  base_version_id INTEGER NOT NULL, main_version_id INTEGER NOT NULL, draft_version_id INTEGER NOT NULL,
  merged_version_id INTEGER, merged_by TEXT NOT NULL, created_at TEXT NOT NULL,
  ok INTEGER NOT NULL, decisions TEXT, self_check TEXT, writer TEXT, notices TEXT, impact TEXT, interactions TEXT
);
CREATE TABLE IF NOT EXISTS comments (
  id INTEGER PRIMARY KEY, cr_id INTEGER NOT NULL REFERENCES change_requests(id), parent_id INTEGER,
  author_id TEXT NOT NULL REFERENCES users(id), body TEXT NOT NULL,
  anchor TEXT, version_id INTEGER, resolved INTEGER NOT NULL DEFAULT 0, resolved_by TEXT, resolved_at TEXT,
  created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS events (
  id INTEGER PRIMARY KEY, workspace_id INTEGER, file_id INTEGER, cr_id INTEGER,
  type TEXT NOT NULL, actor_id TEXT, data TEXT, created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS check_runs (
  id INTEGER PRIMARY KEY, cr_id INTEGER NOT NULL, version_id INTEGER NOT NULL,
  check_key TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL,
  summary TEXT NOT NULL DEFAULT '', details TEXT, runner TEXT NOT NULL,
  started_at TEXT NOT NULL, completed_at TEXT
);
-- derived data, safe to delete: what changed between two file contents (for lists and headers)
CREATE TABLE IF NOT EXISTS diff_summaries (
  a_blob TEXT NOT NULL, b_blob TEXT NOT NULL, engine TEXT NOT NULL,
  counts TEXT NOT NULL, summary TEXT NOT NULL,
  PRIMARY KEY (a_blob, b_blob, engine)
);
CREATE INDEX IF NOT EXISTS idx_versions_file ON versions(file_id);
CREATE INDEX IF NOT EXISTS idx_events_cr ON events(cr_id);
CREATE INDEX IF NOT EXISTS idx_comments_cr ON comments(cr_id);
`;

export class Db {
  readonly raw: DatabaseSync;
  /** Clock override so the seed script can write a realistic history. */
  clock: () => Date = () => new Date();

  constructor(file = path.join(DATA_DIR, 'countersign.db')) {
    if (file !== ':memory:') mkdirSync(path.dirname(file), { recursive: true });
    this.raw = new DatabaseSync(file);
    this.raw.exec('PRAGMA journal_mode = WAL; PRAGMA foreign_keys = ON;');
    const v = Number(
      (this.raw.prepare('PRAGMA user_version').get() as { user_version: number }).user_version,
    );
    const hasTables = !!this.raw
      .prepare("SELECT name FROM sqlite_master WHERE type='table' AND name='users'")
      .get();
    if (hasTables && v < SCHEMA_VERSION) {
      throw new Error(
        'The demo database was created by an older version of this app. Run `npm run reset` to recreate it.',
      );
    }
    this.raw.exec(SCHEMA);
    this.raw.exec(`PRAGMA user_version = ${SCHEMA_VERSION}`);
  }

  now(): string {
    return this.clock().toISOString();
  }

  /** Every row of a query. `T` is the row type the caller expects (see rows.ts); it is not checked. */
  all<T extends object>(sql: string, ...params: SQLInputValue[]): T[] {
    return this.raw
      .prepare(sql)
      .all(...params)
      .map((r) => ({ ...r })) as T[];
  }
  /** The first row of a query, or undefined. */
  get<T extends object>(sql: string, ...params: SQLInputValue[]): T | undefined {
    const r = this.raw.prepare(sql).get(...params);
    return r ? ({ ...r } as T) : undefined;
  }
  /**
   * The single number an aggregate query returns (`SELECT COUNT(*)`,
   * `SELECT COALESCE(MAX(x), 0)`). Aggregates always return one row.
   */
  scalar(sql: string, ...params: SQLInputValue[]): number {
    const row = this.raw.prepare(sql).get(...params);
    const value = row ? Object.values(row)[0] : undefined;
    if (typeof value !== 'number') throw new Error(`Expected one number from: ${sql}`);
    return value;
  }

  /** Run a statement; `id` is the rowid of an inserted row. */
  run(sql: string, ...params: SQLInputValue[]): { id: number; changes: number } {
    const r = this.raw.prepare(sql).run(...params);
    return { id: Number(r.lastInsertRowid), changes: Number(r.changes) };
  }
  tx<T>(fn: () => T): T {
    this.raw.exec('BEGIN');
    try {
      const out = fn();
      this.raw.exec('COMMIT');
      return out;
    } catch (e) {
      this.raw.exec('ROLLBACK');
      throw e;
    }
  }
}
