/**
 * How a workbook merge's comparison (its starting point to the version reviewed) matched each
 * sheet's rows, as it said when the merge was made, so the evidence of a merged request says what
 * that comparison did, never what comparing again would do. JSON
 * {sheet, by, uncertainRows}[]; null for a merge recorded before this, for a document's, and when
 * the comparison could not be made.
 */
import type { Migration } from '../migrate';

export const mergeRowMatching: Migration = {
  version: 23,
  name: 'row matching kept with the merge',
  up: `
ALTER TABLE merges ADD COLUMN row_matching TEXT;
`,
};
