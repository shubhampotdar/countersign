/**
 * The sheets a merge's comparison matched rows by a key column (R3), as that comparison reported
 * them when the merge was made, so its evidence never changes when someone picks another key
 * afterwards. JSON RowsMatchedByKey ({sheet, column, header}[]); null when every sheet's rows
 * were matched by what they hold, and for a merge recorded before this.
 */
import type { Migration } from '../migrate';

export const mergeRowKeys: Migration = {
  version: 22,
  name: 'rows matched by key',
  up: `
ALTER TABLE merges ADD COLUMN rows_matched_by_key TEXT;
`,
};
