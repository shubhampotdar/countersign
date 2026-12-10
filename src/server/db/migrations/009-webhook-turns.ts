/**
 * Webhooks that share the sender fairly (D19): when one that timed out may be
 * tried again, and how many events were dropped for a full queue since when.
 */
import type { Migration } from '../migrate';

export const webhookTurns: Migration = {
  version: 9,
  name: 'webhook turns and dropped events',
  up: `
ALTER TABLE webhooks ADD COLUMN held_until TEXT;
ALTER TABLE webhooks ADD COLUMN dropped_count INTEGER NOT NULL DEFAULT 0;
ALTER TABLE webhooks ADD COLUMN dropped_since TEXT;
`,
};
