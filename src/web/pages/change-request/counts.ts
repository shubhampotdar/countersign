/** Reading a change request's diff counts, which differ between workbooks and documents. */
import type { DocDiff, WorkbookDiff } from '../../../engine/browser';

type WorkbookCounts = WorkbookDiff['counts'];
type DocumentCounts = DocDiff['counts'];

export function isWorkbookCounts(
  counts: WorkbookCounts | DocumentCounts,
): counts is WorkbookCounts {
  return 'input' in counts;
}

/** The engine's summary of a comparison that lists nothing at all (its one rule for "No changes"). */
export const NO_CHANGES = 'No changes';

/**
 * The number on the Changes tab: changes someone made. Null (no number) when the counts say 0
 * but the comparison lists something (a table, column widths): the counts miss it, and a 0 beside
 * it would say there was nothing. The server counts them
 * (`changes`, items such as defined names and headers included); counts from
 * the engine alone are summed here, leaving out recalculated cells (they follow
 * from the others) and formulas typed over, which the formula count already
 * includes.
 */
export function changeCount(
  counts: (WorkbookCounts | DocumentCounts) & { changes?: number },
  summary: string,
): number | null {
  const counted = countOf(counts);
  return counted === 0 && summary !== NO_CHANGES ? null : counted;
}

function countOf(counts: (WorkbookCounts | DocumentCounts) & { changes?: number }): number {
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
