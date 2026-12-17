/**
 * Whether a workspace combines two edits to different sentences of one Word paragraph, keeping
 * both (the engine's way, so on for every workspace there is), or asks about each such
 * paragraph as a conflict. Each merge of a document keeps the choice it was made with, for its
 * evidence; null for a workbook, and for a merge recorded before this.
 */
import type { Migration } from '../migrate';

export const combineWords: Migration = {
  version: 20,
  name: 'combine words',
  up: `
ALTER TABLE workspaces ADD COLUMN combine_words INTEGER NOT NULL DEFAULT 1
  CHECK (combine_words IN (0, 1));
ALTER TABLE merges ADD COLUMN combine_words INTEGER CHECK (combine_words IN (0, 1));
`,
};
