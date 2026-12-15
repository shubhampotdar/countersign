/**
 * A merge keeps what it did not carry (the self-check's `notCarried`:
 * formatting and parts beyond the cells, each named by place) beside what
 * writing lost, and shows it the same way. Merges recorded before this keep none.
 */
import type { Migration } from '../migrate';

export const whatAMergeDidNotCarry: Migration = {
  version: 16,
  name: 'what a merge did not carry',
  up: `ALTER TABLE merges ADD COLUMN not_carried TEXT;`,
};
