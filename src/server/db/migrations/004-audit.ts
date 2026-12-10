/**
 * Roles and the audit log (D8, D16).
 *
 * `audit_events` records security-relevant actions, apart from the activity
 * people see on a file. It is append-only: triggers refuse to change or
 * delete a row, and its ids are AUTOINCREMENT, so none is ever given twice.
 * It names people and things by id and, in `actor_name` and `target_label`,
 * by what they were called then, and has no foreign keys, so nothing done
 * later can stop an event from being kept.
 *
 * A workspace can let only its owners merge; the instance's settings, such as
 * who may create a workspace, are rows of `instance`.
 */
import type { Migration } from '../migrate';

export const audit: Migration = {
  version: 4,
  name: 'roles and the audit log',
  up: `
CREATE TABLE audit_events (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  at TEXT NOT NULL,
  actor_id TEXT,
  actor_name TEXT,
  action TEXT NOT NULL,
  target_type TEXT,
  target_id TEXT,
  target_label TEXT,
  workspace_id INTEGER,
  address TEXT,
  request_id TEXT,
  detail TEXT NOT NULL DEFAULT '{}'
);
CREATE INDEX idx_audit_events_actor ON audit_events (actor_id, id);
CREATE INDEX idx_audit_events_workspace ON audit_events (workspace_id, id);
CREATE INDEX idx_audit_events_action ON audit_events (action, id);

CREATE TRIGGER audit_events_kept_as_written BEFORE UPDATE ON audit_events
BEGIN
  SELECT RAISE(ABORT, 'The audit log is append-only: an event cannot be changed.');
END;
CREATE TRIGGER audit_events_kept BEFORE DELETE ON audit_events
BEGIN
  SELECT RAISE(ABORT, 'The audit log is append-only: an event cannot be deleted.');
END;

ALTER TABLE workspaces ADD COLUMN only_owners_merge INTEGER NOT NULL DEFAULT 0
  CHECK (only_owners_merge IN (0, 1));
CREATE INDEX idx_workspace_members_workspace ON workspace_members (workspace_id, role);
`,
};
