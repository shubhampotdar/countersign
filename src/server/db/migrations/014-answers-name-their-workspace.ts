/**
 * A kept answer names the workspace its write was made in, so asking what
 * became of a key gives the answer's body only to someone who may still open
 * that workspace (api/keys.ts). Answers kept before this name none: their
 * body is not given, only that the write was made.
 */
import type { Migration } from '../migrate';

export const answersNameTheirWorkspace: Migration = {
  version: 14,
  name: 'kept answers name their workspace',
  up: `ALTER TABLE idempotency_keys ADD COLUMN workspace_id INTEGER;`,
};
