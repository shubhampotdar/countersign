/**
 * Following formulas from the selected cell: for a recalculated cell, the
 * edits that moved it; for an edited cell (or an inserted or deleted row or
 * column), the key outputs it feeds.
 */
import {
  driversOfDetailed,
  outputsFedDetailed,
  type Driver,
  type CellChange,
  type DriverRef,
  type Pos,
  type SheetDiff,
  type WorkbookModel,
} from '../../../engine/browser';
import type { KeyOutputPlacement } from '../../../shared/api/change-requests';
import type { Selection } from '../sheet-grid/addresses';

/** One edit of the diff with the cells it covers on each side. */
export type Edit = Driver;

export interface CellTrace {
  /** a recalculated cell: the edits upstream of it */
  movedBy?: DriverRef[];
  /** an edited cell: the labels of the key outputs downstream of it */
  feeds?: string[];
  /** why the trace was cut short, in the engine's words; what it found so far is still listed */
  notice?: string;
  /** a list the server cut: how many entries it has in all (`movedBy`, `feeds` show the first) */
  movedByCount?: number;
  feedsCount?: number;
  /** the server is still following the formulas */
  following?: true;
}

const STRUCTURAL_EDITS: ReadonlySet<Edit['kind']> = new Set([
  'rowsInserted',
  'rowsDeleted',
  'colsInserted',
  'colsDeleted',
]);

/** The inserted or deleted row or column the selection sits on, if any. */
function structuralEditAt(edits: Edit[], sheet: SheetDiff, selected: Selection): Edit | undefined {
  const onOldSide = selected.side === 'old';
  const sheetName = onOldSide ? sheet.oldName : sheet.newName;
  return edits.find((edit) => {
    const { focus } = edit;
    if (!focus || !STRUCTURAL_EDITS.has(edit.kind)) return false;
    if ((focus.side === 'old') !== onOldSide || focus.sheet !== sheetName) return false;
    return edit.kind.startsWith('rows') ? focus.r === selected.r : focus.c === selected.c;
  });
}

export function traceCell({
  selected,
  sheet,
  change,
  edits,
  before,
  after,
  outputs,
}: {
  selected: Selection;
  sheet: SheetDiff;
  /** the selected cell's change, if it changed */
  change: CellChange | undefined;
  edits: Edit[];
  before: WorkbookModel;
  after: WorkbookModel;
  outputs: KeyOutputPlacement[] | null | undefined;
}): CellTrace | null {
  const here: Pos | null =
    selected.side === 'new' && sheet.newName
      ? { sheet: sheet.newName, r: selected.r, c: selected.c }
      : null;
  if (change?.type === 'recalc') {
    const was = sheet.oldName ? { sheet: sheet.oldName, r: change.oldR, c: change.oldC } : null;
    const { drivers, notice } = driversOfDetailed(before, after, edits, {
      after: here,
      before: was,
    });
    return notice ? { movedBy: drivers, notice } : { movedBy: drivers };
  }
  if (!outputs?.length) return null;
  let cells: { after?: Pos[]; before?: Pos[] } | null = null;
  const edited = change?.type === 'input' || change?.type === 'formula';
  if (edited && here) {
    cells = { after: [here] };
  } else {
    const edit = structuralEditAt(edits, sheet, selected);
    if (edit) cells = { after: edit.after, before: edit.before };
  }
  if (!cells) return null;
  const { labels, notice } = outputsFedDetailed(before, after, cells, outputs);
  return notice ? { feeds: labels, notice } : { feeds: labels };
}
