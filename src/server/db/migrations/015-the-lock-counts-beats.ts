/**
 * The server holding the data folder counts its heartbeats. Whether it is
 * alive is decided by watching the count move, never by comparing the time it
 * wrote with this machine's clock: clocks differ between machines and jump.
 */
import type { Migration } from '../migrate';

export const theLockCountsBeats: Migration = {
  version: 15,
  name: 'the lock counts heartbeats',
  up: `ALTER TABLE server_lock ADD COLUMN beats INTEGER NOT NULL DEFAULT 0;`,
};
