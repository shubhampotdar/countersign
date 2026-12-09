/** Reading a change request's diff counts, which differ between workbooks and documents. */
import type { DocDiff, WorkbookDiff } from '../../../engine/browser';

type WorkbookCounts = WorkbookDiff['counts'];
type DocumentCounts = DocDiff['counts'];

export function isWorkbookCounts(
  counts: WorkbookCounts | DocumentCounts,
): counts is WorkbookCounts {
  return 'input' in counts;
}

/**
 * The number on the Changes tab: changes someone made. Recalculated cells are
 * left out (they follow from the others), and so are formulas typed over,
 * which the formula count already includes.
 */
export function changeCount(counts: WorkbookCounts | DocumentCounts): number {
  if (isWorkbookCounts(counts)) {
    return (
      counts.input +
      counts.formula +
      counts.rowsInserted +
      counts.rowsDeleted +
      counts.colsInserted +
      counts.colsDeleted +
      counts.format +
      counts.sheetsAdded +
      counts.sheetsRemoved +
      counts.sheetsRenamed
    );
  }
  return counts.modified + counts.inserted + counts.deleted + counts.moved;
}
