/**
 * The workbook change list as data: one entry per sheet-level change,
 * inserted or deleted row or column, or run of cells that changed the same
 * way; where each entry lives on the grid; and which entry a cell belongs to.
 * Pure functions, so the list, Previous/Next and "show this driver" agree.
 */
import type {
  CellChange,
  ChangeRun,
  SheetDiff,
  StructuralChange,
  WorkbookDiff,
} from '../../../engine/browser';
import { structuralKindKey, type KindKey } from '../../../shared/kinds';
import type { Selection } from '../sheet-grid/addresses';
import { movedRowsOf, type MovedRow } from './row-matching';

interface ItemBase {
  /** index into `diff.sheets` */
  sheetIndex: number;
  kind: KindKey;
}

export type ChangeItem =
  | (ItemBase & { type: 'sheet'; text: string })
  | (ItemBase & {
      type: 'structural';
      change: StructuralChange;
      /** the record this removed or added row is one side of, when it only changed place */
      move?: MovedRow;
    })
  | (ItemBase & { type: 'run'; run: ChangeRun; firstCell: CellChange });

/** A place on one side of the diff, as a driver or a link names it. */
export interface Place {
  sheet: string;
  r: number;
  c: number;
  side?: Selection['side'];
}

/** A typed value over a formula is its own kind; otherwise the kind is the change type. */
export function runKind(change: { type: CellChange['type']; hardcoded?: boolean }): KindKey {
  return change.hardcoded ? 'hardcoded' : change.type;
}

/** A line added past the end of the data is its own kind (added at the end), not an insertion. */
function structuralKind(change: StructuralChange): KindKey {
  // every kind the engine gives a row or column change is in the shared table
  return structuralKindKey(change) ?? 'items';
}

export function isInsertion(change: StructuralChange): boolean {
  return change.kind.endsWith('inserted');
}

export function isRowChange(change: StructuralChange): boolean {
  return change.kind.startsWith('row');
}

/** Runs for a sheet; a diff stored before runs were computed gets one run per changed cell. */
function runsOf(sheet: SheetDiff): ChangeRun[] {
  // the type says always present, but a diff stored before runs existed has none
  if (sheet.runs) return sheet.runs;
  return sheet.changes.map((change, index) => ({
    type: change.type,
    hardcoded: change.hardcoded,
    r1: change.newR,
    c1: change.newC,
    r2: change.newR,
    c2: change.newC,
    range: change.newAddr,
    count: 1,
    label: change.label,
    first: index,
  }));
}

/** Every entry of the change list, sheet by sheet: sheet changes, then rows and columns, then cells. */
export function changeItems(diff: WorkbookDiff): ChangeItem[] {
  const items: ChangeItem[] = [];
  diff.sheets.forEach((sheet, sheetIndex) => {
    if (sheet.status === 'added') {
      items.push({
        type: 'sheet',
        sheetIndex,
        kind: 'sheetsAdded',
        text: `Sheet added: ${sheet.newName}`,
      });
    }
    if (sheet.status === 'removed') {
      items.push({
        type: 'sheet',
        sheetIndex,
        kind: 'sheetsRemoved',
        text: `Sheet removed: ${sheet.oldName}`,
      });
    }
    if (sheet.status === 'renamed') {
      items.push({
        type: 'sheet',
        sheetIndex,
        kind: 'sheetsRenamed',
        text: `Sheet renamed: ${sheet.oldName} → ${sheet.newName}`,
      });
    }
    const moves = movedRowsOf(sheet);
    for (const change of sheet.structural) {
      // a removed row is a move's earlier side, an added row its later side
      const move = isRowChange(change)
        ? moves.find((m) => (isInsertion(change) ? m.to : m.from) === change.index)
        : undefined;
      items.push({
        type: 'structural',
        sheetIndex,
        kind: structuralKind(change),
        change,
        ...(move ? { move } : {}),
      });
    }
    for (const run of runsOf(sheet)) {
      items.push({
        type: 'run',
        sheetIndex,
        kind: runKind(run),
        run,
        firstCell: sheet.changes[run.first],
      });
    }
  });
  return items;
}

/** A stable key for a list entry: entries of one sheet differ by kind and position. */
export function itemKey(item: ChangeItem): string {
  switch (item.type) {
    case 'sheet':
      return `${item.sheetIndex}:${item.kind}`;
    case 'structural':
      return `${item.sheetIndex}:${item.change.kind}:${item.change.index}`;
    case 'run':
      return `${item.sheetIndex}:run:${item.run.range}`;
  }
}

/** Whether a kind filter (empty: show everything) lets an entry through. */
export function passesFilter(item: ChangeItem, active: ReadonlySet<KindKey>): boolean {
  return active.size === 0 || active.has(item.kind);
}

/**
 * What Previous/Next steps through: what the list shows, with recalculated
 * runs only when that filter is on (otherwise they sit folded under a toggle).
 */
export function navigableItems(items: ChangeItem[], active: ReadonlySet<KindKey>): ChangeItem[] {
  return items.filter(
    (item) => passesFilter(item, active) && (item.kind !== 'recalc' || active.has('recalc')),
  );
}

/** Where Previous/Next lands: wraps around, and starts from either end when nothing is current. */
export function stepIndex(position: number, direction: 1 | -1, total: number): number {
  if (position >= 0) return (position + direction + total) % total;
  return direction === 1 ? 0 : total - 1;
}

/**
 * "3 of 12", "12 changes", "no changes". With nothing to step through but something else listed
 * (items, what is also different), it is not "no changes".
 */
export function navPosText(position: number, total: number, listsMore: boolean): string {
  if (!total) return listsMore ? 'nothing to step through' : 'no changes';
  if (position < 0) return `${total} changes`;
  return `${position + 1} of ${total}`;
}

/** The cell to select for an entry: a run's first cell, the start of a row or column, or none for a sheet. */
export function selectionFor(item: ChangeItem, sheets: SheetDiff[]): Selection | null {
  if (item.type === 'sheet') return null;
  if (item.type === 'run') return { r: item.run.r1, c: item.run.c1, side: 'new' };
  const { change } = item;
  const inserted = isInsertion(change);
  const side: Selection['side'] = inserted ? 'new' : 'old';
  if (isRowChange(change)) return { r: change.index, c: 1, side };
  // a column: its cell in the first row that exists on the same side
  const firstRow = sheets[item.sheetIndex].rows.find((entry) => entry[side] !== null);
  return { r: firstRow?.[side] ?? 1, c: change.index, side };
}

function inRun(run: ChangeRun, r: number, c: number): boolean {
  return r >= run.r1 && r <= run.r2 && c >= run.c1 && c <= run.c2;
}

/** The change-list entry at a place: a run containing the cell, a row or column, or a sheet. */
export function itemAt(
  items: ChangeItem[],
  sheets: SheetDiff[],
  place: Place,
): ChangeItem | undefined {
  const onOldSide = place.side === 'old';
  return items.find((item) => {
    const sheet = sheets[item.sheetIndex];
    const sheetName = onOldSide ? sheet.oldName : sheet.newName;
    if (sheetName !== place.sheet) return false;
    if (item.type === 'run') return !onOldSide && inRun(item.run, place.r, place.c);
    if (item.type === 'structural') {
      // insertions are found on the new side, deletions on the old
      if (onOldSide === isInsertion(item.change)) return false;
      const index = isRowChange(item.change) ? place.r : place.c;
      return index === item.change.index;
    }
    // drivers name a whole added or removed sheet by its top-left cell
    return item.kind !== 'sheetsRenamed' && place.r === 1 && place.c === 1;
  });
}
