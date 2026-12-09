/**
 * Secrets that belong to this installation, made on first use and kept with
 * the data, so a backup restored elsewhere still recognises what it signed:
 * the key of the HMAC on version stamps (D17).
 *
 * And what the database is, for life: the demo's sample data, marked by the
 * seed with a row `kind = demo`, or a real instance, with no such row. Demo
 * mode opens only the first; a real instance only the second (D9).
 */
import type { Migration } from '../migrate';

export const instanceKeys: Migration = {
  version: 3,
  name: 'instance keys and the demo marker',
  up: `
CREATE TABLE instance_keys (
  name TEXT PRIMARY KEY,
  value TEXT NOT NULL,
  created_at TEXT NOT NULL
);

CREATE TABLE instance (
  name TEXT PRIMARY KEY,
  value TEXT NOT NULL,
  created_at TEXT NOT NULL
);
`,
};
