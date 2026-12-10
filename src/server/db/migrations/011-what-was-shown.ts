/**
 * What a write was based on, so it can be refused when that is no longer so:
 * a revision on workspace settings and on webhooks, and the draft's newest
 * version when a returned copy was placed. And the answers kept for an
 * `Idempotency-Key`, so a write whose answer was lost can be asked again.
 */
import type { Migration } from '../migrate';

export const whatWasShown: Migration = {
  version: 11,
  name: 'revisions, placed copies pinned, idempotency keys',
  up: `
ALTER TABLE workspaces ADD COLUMN settings_revision INTEGER NOT NULL DEFAULT 1;
ALTER TABLE webhooks ADD COLUMN revision INTEGER NOT NULL DEFAULT 1;
ALTER TABLE placed_copies ADD COLUMN draft_head_id INTEGER;
CREATE TABLE idempotency_keys (
  user_id TEXT NOT NULL,
  key TEXT NOT NULL,
  -- the route and a hash of the request: the same key on another request is refused
  request_hash TEXT NOT NULL,
  status TEXT NOT NULL CHECK (status IN ('running', 'done')),
  response_status INTEGER,
  -- the JSON answer: ids and records, never a file's content
  response_body TEXT,
  created_at INTEGER NOT NULL,
  expires_at INTEGER NOT NULL,
  PRIMARY KEY (user_id, key)
) WITHOUT ROWID;
CREATE INDEX idx_idempotency_keys_expires ON idempotency_keys (expires_at);
`,
};
