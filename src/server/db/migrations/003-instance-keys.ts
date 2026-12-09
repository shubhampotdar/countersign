/**
 * Secrets that belong to this installation, made on first use and kept with
 * the data, so a backup restored elsewhere still recognises what it signed:
 * the key of the HMAC on version stamps (D17).
 */
import type { Migration } from '../migrate';

export const instanceKeys: Migration = {
  version: 3,
  name: 'instance keys',
  up: `
CREATE TABLE instance_keys (
  name TEXT PRIMARY KEY,
  value TEXT NOT NULL,
  created_at TEXT NOT NULL
);
`,
};
