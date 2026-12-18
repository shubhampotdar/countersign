/**
 * The cell details' trace, followed on the server (R5): the page no longer needs both whole
 * workbooks to say what moved a cell or which key outputs it feeds. Used where the comparison is
 * of two stored versions; comparisons of uploads and the merged file's preview trace in the page.
 */
import type { CellChange } from '../../../engine/browser';
import type { SheetDiff } from '../../../shared/api/engine';
import { traceCell } from '../../../shared/api/versions';
import { useApi } from '../../api/hooks';
import type { Selection } from '../sheet-grid/addresses';
import type { CellTrace } from './trace';

/** The two stored versions a comparison is of: `before` is the earlier. */
export interface ComparedVersions {
  before: number;
  after: number;
}

/** Whether the selected cell sits on a row or column one version inserted or deleted. */
function onChangedLine(sheet: SheetDiff, selected: Selection): boolean {
  const at = (entry: { old: number | null; new: number | null }, n: number): boolean =>
    (selected.side === 'old' ? entry.old : entry.new) === n;
  return (
    sheet.rows.some((entry) => entry.status !== 'same' && at(entry, selected.r)) ||
    sheet.cols.some((entry) => entry.status !== 'same' && at(entry, selected.c))
  );
}

/**
 * Only a cell with something to follow is asked about, as the page's own trace does: a changed
 * cell, or one on an inserted or deleted line.
 */
function worthTracing(
  sheet: SheetDiff,
  selected: Selection,
  change: CellChange | undefined,
): boolean {
  if (change && change.type !== 'format') return true;
  return onChangedLine(sheet, selected);
}

export function useServerTrace({
  versions,
  crId,
  sheet,
  selected,
  change,
}: {
  /** null: not a comparison of stored versions, so nothing is asked */
  versions: ComparedVersions | null;
  /** the change request whose comparison this is: its formulas are followed by its row keys */
  crId?: number;
  sheet: SheetDiff | undefined;
  selected: Selection | null;
  change: CellChange | undefined;
}): CellTrace | null {
  const sheetName = selected?.side === 'old' ? sheet?.oldName : sheet?.newName;
  const ask =
    versions && sheet && selected && sheetName && worthTracing(sheet, selected, change)
      ? {
          params: { a: versions.before, b: versions.after },
          query: {
            side: selected.side,
            sheet: sheetName,
            r: String(selected.r),
            c: String(selected.c),
            ...(crId === undefined ? {} : { cr: String(crId) }),
          },
        }
      : null;
  const { data, error, loading } = useApi(traceCell, ask);
  if (!ask) return null;
  if (loading) return { following: true };
  // a trace that could not be had must not read as one that found nothing
  if (error) return { notice: `The formulas could not be followed just now: ${error.message}` };
  const trace = data?.trace;
  if (!trace) return null;
  return {
    ...(trace.movedBy ? { movedBy: trace.movedBy } : {}),
    ...(trace.feeds ? { feeds: trace.feeds } : {}),
    ...(trace.movedByCount === undefined ? {} : { movedByCount: trace.movedByCount }),
    ...(trace.feedsCount === undefined ? {} : { feedsCount: trace.feedsCount }),
    ...(trace.notice ? { notice: trace.notice } : {}),
  };
}
