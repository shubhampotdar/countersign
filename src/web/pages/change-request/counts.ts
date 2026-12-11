/**
 * Reading a change request's diff counts, which differ between workbooks and documents. Every number
 * is one the engine counted: the web shows it as it is and works none out, so a count missing from
 * an answer reads "not known", never 0 or a sum of the others.
 */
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
 * The number on the Changes tab: the engine's `changes`, every entry the comparison lists (items
 * included). Null (not known) when the answer has no `changes`, or when it says 0 beside a
 * comparison that lists something: a 0 there would say there was nothing.
 */
export function changeCount(
  counts: (WorkbookCounts | DocumentCounts) & { changes?: number },
  summary: string,
): number | null {
  const { changes } = counts;
  if (typeof changes !== 'number') return null;
  return changes === 0 && summary !== NO_CHANGES ? null : changes;
}
