/**
 * Webhooks that keep failing (D19): how many tries in a row have failed and
 * since when, and when and why the server turned one off. And the pending
 * deliveries of a webhook, found by index, for the cap on how many may wait.
 */
import type { Migration } from '../migrate';

export const webhookLimits: Migration = {
  version: 8,
  name: 'webhook failures and limits',
  up: `
ALTER TABLE webhooks ADD COLUMN consecutive_failures INTEGER NOT NULL DEFAULT 0;
ALTER TABLE webhooks ADD COLUMN failing_since TEXT;
ALTER TABLE webhooks ADD COLUMN disabled_at TEXT;
ALTER TABLE webhooks ADD COLUMN disabled_reason TEXT;
CREATE INDEX idx_webhook_deliveries_pending ON webhook_deliveries (webhook_id, id)
  WHERE status = 'pending';
`,
};
