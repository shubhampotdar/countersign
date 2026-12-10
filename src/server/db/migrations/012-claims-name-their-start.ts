/**
 * An Idempotency-Key's claim names the process start that made it, so a claim
 * left `running` by a process that stopped is let go rather than refusing
 * every retry until it expires. Claims made before this have no start: they
 * are let go, like any claim from an earlier start.
 */
import type { Migration } from '../migrate';

export const claimsNameTheirStart: Migration = {
  version: 12,
  name: 'idempotency claims name their process start',
  up: `ALTER TABLE idempotency_keys ADD COLUMN claimed_by TEXT NOT NULL DEFAULT '';`,
};
