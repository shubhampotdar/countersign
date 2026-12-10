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
 * The number on the Changes tab: changes someone made. The server counts them
 * (`changes`, items such as defined names and headers included); counts from
 * the engine alone are summed here, leaving out recalculated cells (they follow
 * from the others) and formulas typed over, which the formula count already
 * includes.
 */
export function changeCount(
  counts: (WorkbookCounts | DocumentCounts) & { changes?: number },
): number {
  if (typeof counts.changes === 'number') return counts.changes;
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
