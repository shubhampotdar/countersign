/**
 * The row keys a review was given under, and a merge made by (JSON RowKey[]).
 *
 * The file's row keys when a review was given (`rowKeysId`: '' for none), so an approval counts
 * only for the comparison it saw: rows matched by other keys pair other records, and the merge
 * would write something nobody approved. Null for a review given before this, read as no keys.
 * A workbook merge's keys, so its request is compared as it was merged whatever the file says
 * after; null for a document's and a merge recorded before (read from its rows_matched_by_key).
 */
import type { Migration } from '../migrate';

export const reviewRowKeys: Migration = {
  version: 25,
  name: 'the row keys a review was given under and a merge made by',
  up: `
ALTER TABLE reviews ADD COLUMN row_keys TEXT;
ALTER TABLE merges ADD COLUMN row_keys TEXT;
`,
};
