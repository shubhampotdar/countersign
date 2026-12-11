/** Counts of a comparison that lists nothing, with every field the contract requires, to build on. */
import type { DocCounts, SheetCounts, WorkbookCounts } from '../../../src/shared/api/engine';

export const NO_SHEET_COUNTS: SheetCounts = {
  input: 0,
  formula: 0,
  recalc: 0,
  format: 0,
  hardcoded: 0,
  rowsInserted: 0,
  rowsDeleted: 0,
  colsInserted: 0,
  colsDeleted: 0,
  rowsAdded: 0,
  colsAdded: 0,
  formulaOnly: 0,
  linesInserted: 0,
  linesDeleted: 0,
  edits: 0,
  changes: 0,
};

export const NO_WORKBOOK_COUNTS: WorkbookCounts = {
  ...NO_SHEET_COUNTS,
  sheetsAdded: 0,
  sheetsRemoved: 0,
  sheetsRenamed: 0,
  sheetsChanged: 0,
  items: 0,
  alsoDifferent: 0,
};

export const NO_DOC_COUNTS: DocCounts = {
  modified: 0,
  inserted: 0,
  deleted: 0,
  moved: 0,
  wordsAdded: 0,
  wordsRemoved: 0,
  items: 0,
  alsoDifferent: 0,
  changes: 0,
};
