/**
 * The schema of the proof of concept, exactly as it was (schema version 2 there), so a
 * database it made is adopted without change. Never edit this migration: add a new one.
 */
import type { Migration } from '../migrate';

export const initial: Migration = {
  version: 1,
  name: 'initial schema',
  up: `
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
`,
};
