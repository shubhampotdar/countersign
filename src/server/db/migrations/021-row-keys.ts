/**
 * "Match rows by…" (R3): for a sheet of a workbook, the column that says which row is which (an
 * invoice number, a property id), so comparisons match rows by it. One per sheet of a file; the
 * sheet is named as it was given and matched in any letters (`sheet_key`, lowercased), as Excel
 * matches sheet names.
 */
import type { Migration } from '../migrate';

export const rowKeys: Migration = {
  version: 21,
  name: 'row keys',
  up: `
CREATE TABLE file_row_keys (
  file_id INTEGER NOT NULL REFERENCES files(id) ON DELETE CASCADE,
  sheet_key TEXT NOT NULL,
  sheet TEXT NOT NULL,
  column_number INTEGER NOT NULL CHECK (column_number BETWEEN 1 AND 16384),
  PRIMARY KEY (file_id, sheet_key)
);
`,
};
