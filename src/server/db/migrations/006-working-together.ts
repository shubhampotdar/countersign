/**
 * What people working together need: notifications and their email queue
 * (D18), mentions, review rules (D21), reported checks (D20) and webhooks
 * (D19).
 */
import type { Migration } from '../migrate';

export const workingTogether: Migration = {
  version: 6,
  name: 'notifications, review rules, reported checks and webhooks',
  up: `
ALTER TABLE workspaces ADD COLUMN required_checks TEXT NOT NULL DEFAULT '[]';

CREATE TABLE file_default_reviewers (
  file_id INTEGER NOT NULL REFERENCES files(id),
  user_id TEXT NOT NULL REFERENCES users(id),
  PRIMARY KEY (file_id, user_id)
) WITHOUT ROWID;

ALTER TABLE comments ADD COLUMN mentions TEXT NOT NULL DEFAULT '[]';
CREATE INDEX idx_comments_thread ON comments (cr_id, parent_id, id);
CREATE INDEX idx_comments_replies ON comments (parent_id, id) WHERE parent_id IS NOT NULL;

-- 'built-in' runs here; 'reported' came through the API from another system
ALTER TABLE check_runs ADD COLUMN source TEXT NOT NULL DEFAULT 'built-in'
  CHECK (source IN ('built-in', 'reported'));
ALTER TABLE check_runs ADD COLUMN details_url TEXT;
ALTER TABLE check_runs ADD COLUMN reported_by TEXT REFERENCES users(id);

CREATE INDEX idx_cr_reviewers_user ON cr_reviewers (user_id, cr_id);
CREATE INDEX idx_change_requests_author ON change_requests (author_id, id);

CREATE TABLE notifications (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  user_id TEXT NOT NULL REFERENCES users(id),
  type TEXT NOT NULL,
  workspace_id INTEGER NOT NULL REFERENCES workspaces(id),
  cr_id INTEGER REFERENCES change_requests(id),
  comment_id INTEGER REFERENCES comments(id),
  actor_id TEXT REFERENCES users(id),
  text TEXT NOT NULL,
  created_at TEXT NOT NULL,
  read_at TEXT
);
CREATE INDEX idx_notifications_user ON notifications (user_id, id);
CREATE INDEX idx_notifications_unread ON notifications (user_id, id) WHERE read_at IS NULL;
CREATE INDEX idx_notifications_at ON notifications (created_at);

-- only the kinds a person turned off or on against the default
CREATE TABLE notification_preferences (
  user_id TEXT NOT NULL REFERENCES users(id),
  type TEXT NOT NULL,
  email INTEGER NOT NULL CHECK (email IN (0, 1)),
  PRIMARY KEY (user_id, type)
) WITHOUT ROWID;

-- email waiting to be sent, and sent email kept for a while
CREATE TABLE email_outbox (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  to_address TEXT NOT NULL,
  subject TEXT NOT NULL,
  text TEXT NOT NULL,
  status TEXT NOT NULL DEFAULT 'pending' CHECK (status IN ('pending', 'sent', 'failed')),
  attempts INTEGER NOT NULL DEFAULT 0,
  next_attempt_at TEXT,
  created_at TEXT NOT NULL,
  sent_at TEXT
);
CREATE INDEX idx_email_outbox_due ON email_outbox (next_attempt_at) WHERE status = 'pending';
CREATE INDEX idx_email_outbox_at ON email_outbox (created_at);

CREATE TABLE webhooks (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  workspace_id INTEGER NOT NULL REFERENCES workspaces(id),
  url TEXT NOT NULL,
  description TEXT NOT NULL DEFAULT '',
  events TEXT NOT NULL,
  active INTEGER NOT NULL DEFAULT 1 CHECK (active IN (0, 1)),
  -- the signing secret, encrypted with the instance's key (AES-256-GCM)
  secret TEXT NOT NULL,
  created_by TEXT NOT NULL REFERENCES users(id),
  created_at TEXT NOT NULL
);
CREATE INDEX idx_webhooks_workspace ON webhooks (workspace_id, id);

CREATE TABLE webhook_deliveries (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  webhook_id INTEGER NOT NULL REFERENCES webhooks(id) ON DELETE CASCADE,
  event TEXT NOT NULL,
  payload TEXT NOT NULL,
  status TEXT NOT NULL DEFAULT 'pending' CHECK (status IN ('pending', 'delivered', 'failed')),
  attempts INTEGER NOT NULL DEFAULT 0,
  response_status INTEGER,
  error TEXT,
  duration_ms INTEGER,
  created_at TEXT NOT NULL,
  last_attempt_at TEXT,
  next_attempt_at TEXT,
  redelivery_of INTEGER REFERENCES webhook_deliveries(id) ON DELETE SET NULL
);
CREATE INDEX idx_webhook_deliveries_webhook ON webhook_deliveries (webhook_id, id);
CREATE INDEX idx_webhook_deliveries_due ON webhook_deliveries (next_attempt_at)
  WHERE status = 'pending';
CREATE INDEX idx_webhook_deliveries_at ON webhook_deliveries (created_at);
CREATE INDEX idx_webhook_deliveries_redelivery ON webhook_deliveries (redelivery_of)
  WHERE redelivery_of IS NOT NULL;

-- returned copies waiting to become a draft; the token itself is never stored
CREATE TABLE placed_copies (
  token_hash TEXT PRIMARY KEY,
  user_id TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  file_id INTEGER NOT NULL REFERENCES files(id) ON DELETE CASCADE,
  blob TEXT NOT NULL,
  -- milliseconds since 1970
  expires_at INTEGER NOT NULL,
  used_at INTEGER
) WITHOUT ROWID;
CREATE INDEX idx_placed_copies_blob ON placed_copies (blob, expires_at);
CREATE INDEX idx_placed_copies_expiry ON placed_copies (expires_at);
`,
};
