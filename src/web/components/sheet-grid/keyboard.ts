/**
 * Moving around the grid from the keyboard, as in a spreadsheet: the arrow keys move one cell,
 * Home and End go to the ends of the row (with Ctrl or Cmd, to the first or last cell of the
 * sheet), and Page Up and Page Down move a screenful of rows.
 */
import type { AxisEntry } from '../../../engine/browser';
import { cellAt } from './axis';

/** A place in the grid as laid out: the index of its row and of its column. */
export interface GridPosition {
  ri: number;
  ci: number;
}

interface Move {
  to: (at: GridPosition, last: GridPosition, page: number) => GridPosition;
  /** which way to keep going when the cell landed on exists on neither side */
  step: GridPosition;
}

const MOVES: Record<string, Move> = {
  ArrowUp: { to: (at) => ({ ...at, ri: at.ri - 1 }), step: { ri: -1, ci: 0 } },
  ArrowDown: { to: (at) => ({ ...at, ri: at.ri + 1 }), step: { ri: 1, ci: 0 } },
  ArrowLeft: { to: (at) => ({ ...at, ci: at.ci - 1 }), step: { ri: 0, ci: -1 } },
  ArrowRight: { to: (at) => ({ ...at, ci: at.ci + 1 }), step: { ri: 0, ci: 1 } },
  Home: { to: (at) => ({ ...at, ci: 0 }), step: { ri: 0, ci: 1 } },
  End: { to: (at, last) => ({ ...at, ci: last.ci }), step: { ri: 0, ci: -1 } },
  PageUp: {
    to: (at, _last, page) => ({ ...at, ri: Math.max(0, at.ri - page) }),
    step: { ri: 1, ci: 0 },
  },
  PageDown: {
    to: (at, last, page) => ({ ...at, ri: Math.min(last.ri, at.ri + page) }),
    step: { ri: -1, ci: 0 },
  },
};

const SHEET_MOVES: Record<string, Move> = {
  Home: { to: () => ({ ri: 0, ci: 0 }), step: { ri: 0, ci: 1 } },
  End: { to: (_at, last) => last, step: { ri: 0, ci: -1 } },
};

/** Whether a key moves around the grid; such keys are not passed on to the page. */
export function isMoveKey(key: string): boolean {
  return key in MOVES;
}

/**
 * Where a key press moves to from `at`, or null when it cannot move (at an edge, or no cell
 * that exists lies that way). `page` is how many rows Page Up and Page Down move.
 */
export function nextPosition(
  key: string,
  toSheetEnd: boolean,
  at: GridPosition,
  rows: AxisEntry[],
  cols: AxisEntry[],
  page: number,
): GridPosition | null {
  const move = (toSheetEnd ? SHEET_MOVES[key] : undefined) ?? MOVES[key];
  if (!move || rows.length === 0 || cols.length === 0) return null;
  const last = { ri: rows.length - 1, ci: cols.length - 1 };
  let next = move.to(at, last, page);
  // where a deleted row meets an inserted column there is no cell: keep going the same way
  while (next.ri >= 0 && next.ri <= last.ri && next.ci >= 0 && next.ci <= last.ci) {
    if (cellAt(rows[next.ri], cols[next.ci])) {
      return next.ri === at.ri && next.ci === at.ci ? null : next;
    }
    next = { ri: next.ri + move.step.ri, ci: next.ci + move.step.ci };
  }
  return null;
}
