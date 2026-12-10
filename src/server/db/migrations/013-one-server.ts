/**
 * The server holding the data folder: one row, written at its start and on
 * every heartbeat, deleted when it stops. A second start refuses while the
 * row's heartbeat moves (serve.ts). Commands and backups never write it.
 */
import type { Migration } from '../migrate';

export const oneServer: Migration = {
  version: 13,
  name: 'one server per data folder',
  up: `CREATE TABLE server_lock (
  slot TEXT PRIMARY KEY CHECK (slot = 'server'),
  start TEXT NOT NULL,
  host TEXT NOT NULL,
  pid INTEGER NOT NULL,
  started_at INTEGER NOT NULL,
  seen_at INTEGER NOT NULL
);`,
};
