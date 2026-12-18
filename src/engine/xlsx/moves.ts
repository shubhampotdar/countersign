/**
 * Records moved, as record identity (the sixteenth review, must 1). The row
 * alignment keeps rows in order, so a record a side moved reads as its row
 * deleted and a row added elsewhere (moved-rows.ts finds which added row is
 * which record, exactly or with an edit). Read so, the merge kept the moved
 * copy whatever the other side did to the record: a record deleted on one
 * side came back, a record both moved appeared twice, and two sorts gave more
 * rows than records. Here each record is one record:
 *
 * - deleted on one side and moved on the other: deleted (the mover's copy
 *   left out), or, where the mover also edited it, a conflict;
 * - moved by both into the same order: one copy (Main's), carrying the
 *   draft's edits of it;
 * - moved by both into different orders: one side's order, asked. The other
 *   side's moves are undone (its copies left out, the rows it deleted to move
 *   them kept as the winner has them) and its edits of those records laid on
 *   the winner's rows.
 *
 * What is left out and kept goes to the rows' merge (merge-axis.ts `dropped`,
 * `kept`), and to the self-check, which holds the merge to it.
 */
import type { AlignPair } from '../common/align';
import type { ConflictLog } from '../common/conflicts';
import { rowMovedDeletedConflict, rowOrderConflict } from './conflicts';
import { rowLabel } from './labels';
import { cellText, editedMovedRows, keyedMovedRows, movedRows } from './moved-rows';
import type { KeyColumns } from './align';
import type { Side } from './plan';
import type { SheetModel } from './types';

/** A record a side moved: its row on that side (1-based), and whether the side also edited it. */
export interface SideMove {
  row: number;
  edited: boolean;
}

/** Each row of the starting point (1-based) a side moved, to where. */
export type Moves = Map<number, SideMove>;

/** The rows a side moved, exactly or with an edit. */
export function sideMoves(
  base: SheetModel,
  side: SheetModel,
  rows: readonly AlignPair[],
  cols: readonly AlignPair[],
  /** the column the person chose to match rows by, in each version (E5): a record moved holds its key */
  key?: KeyColumns,
): Moves {
  const exact = movedRows(base, side, rows, cols);
  const out: Moves = new Map();
  for (const [from, to] of exact) out.set(from, { row: to, edited: false });
  for (const [from, to] of editedMovedRows(base, side, rows, cols, exact))
    out.set(from, { row: to, edited: true });
  if (key)
    for (const [from, to] of keyedMovedRows(base, side, rows, key, out))
      out.set(from, { row: to, edited: true });
  return out;
}

/** A side's cells of a record laid on the other side's copy of it, where that copy is unchanged. */
export interface Lay {
  onto: Side;
  ontoRow: number;
  from: Side;
  fromRow: number;
  baseRow: number;
}

/** What one sheet's moves decided. */
export interface MovePlan {
  /** per side, rows it added that the merge leaves out (1-based, on that side) */
  dropped: Record<Side, Set<number>>;
  /** per side, rows of the starting point it deleted that the merge keeps from the other side */
  kept: Record<Side, Set<number>>;
  /** per side, rows of the starting point whose move by that side was undone or left out */
  undone: Record<Side, Set<number>>;
  lays: Lay[];
}

const other = (side: Side): Side => (side === 'main' ? 'branch' : 'main');

/** Each 1-based line `pairs` holds to its partner, null where deleted. */
function partners(pairs: readonly AlignPair[]): Map<number, number | null> {
  const out = new Map<number, number | null>();
  for (const pair of pairs)
    if (pair.a !== null) out.set(pair.a + 1, pair.b === null ? null : pair.b + 1);
  return out;
}

/** A row's cells as `cellText` reads them, by column: two rows alike have the same. */
function rowSignature(sheet: SheetModel, row: number): string {
  const out: string[] = [];
  for (let c = 1; c <= sheet.colCount; c++) {
    const text = cellText(sheet.cells[`${row}:${c}`]);
    if (text !== undefined) out.push(`${c}:${text}`);
  }
  return out.join('\u0000');
}

/**
 * The rows `loser` added, not moves, that `winner` added too, alike in every
 * cell: one record both sides added, which the merge keeps once, where the
 * winner has it. Where both sides also put rows in different orders, the two
 * copies stand in different places, and both were kept (the round-18 census,
 * imball0202: "Williams" twice).
 */
function addedByBoth(
  input: {
    sheets: Record<Side, SheetModel>;
    rows: Record<Side, readonly AlignPair[]>;
    moves: Record<Side, Moves>;
  },
  winner: Side,
): number[] {
  const loser = other(winner);
  const added = (side: Side): number[] => {
    const targets = new Set([...input.moves[side].values()].map((move) => move.row));
    return input.rows[side]
      .filter((pair) => pair.a === null && pair.b !== null && !targets.has(pair.b + 1))
      .map((pair) => (pair.b as number) + 1);
  };
  const winners = new Map<string, number>();
  for (const row of added(winner)) {
    const signature = rowSignature(input.sheets[winner], row);
    if (signature) winners.set(signature, (winners.get(signature) ?? 0) + 1);
  }
  const out: number[] = [];
  for (const row of added(loser)) {
    const signature = rowSignature(input.sheets[loser], row);
    const left = winners.get(signature);
    if (!signature || !left) continue;
    winners.set(signature, left - 1);
    out.push(row);
  }
  return out;
}

export function decideMoves(input: {
  sheetName: string;
  base: SheetModel;
  sheets: Record<Side, SheetModel>;
  rows: Record<Side, readonly AlignPair[]>;
  moves: Record<Side, Moves>;
  log: ConflictLog;
}): MovePlan {
  const { base, sheets, moves, log } = input;
  const plan: MovePlan = {
    dropped: { main: new Set(), branch: new Set() },
    kept: { main: new Set(), branch: new Set() },
    undone: { main: new Set(), branch: new Set() },
    lays: [],
  };
  if (!moves.main.size && !moves.branch.size) return plan;
  const partnerOf = { main: partners(input.rows.main), branch: partners(input.rows.branch) };
  // where each side has a record of the starting point: moved, kept in place, or nowhere (deleted)
  const placeOf = (side: Side, row: number): number | null =>
    moves[side].get(row)?.row ?? partnerOf[side].get(row) ?? null;
  const handled = new Set<number>();

  // a record deleted on one side, moved on the other: deleted, or asked where the mover edited it
  for (const mover of ['main', 'branch'] as const) {
    const deleter = other(mover);
    for (const [row, move] of moves[mover]) {
      if (placeOf(deleter, row) !== null) continue;
      handled.add(row);
      let keep = false;
      if (move.edited) {
        const conflict = rowMovedDeletedConflict({
          sheetName: input.sheetName,
          base,
          baseRow: row,
          deletedBy: deleter,
          mover: sheets[mover],
          moverRow: move.row,
          label: rowLabel(base, row),
        });
        keep = log.decide(conflict, 'delete') === 'keep';
      }
      if (keep) continue;
      plan.dropped[mover].add(move.row);
      plan.undone[mover].add(row);
    }
  }

  // both sides moved rows: one order
  const both = [...moves.main.keys()].filter((row) => moves.branch.has(row) && !handled.has(row));
  const movedBy = (side: Side) => [...moves[side].keys()].some((row) => !handled.has(row));
  if (!movedBy('main') || !movedBy('branch')) return plan;
  // the records both sides hold, in each side's order
  const held = [...partnerOf.main.keys()].filter(
    (row) => placeOf('main', row) !== null && placeOf('branch', row) !== null,
  );
  const orderOf = (side: Side) =>
    held.toSorted((x, y) => (placeOf(side, x) ?? 0) - (placeOf(side, y) ?? 0));
  const [mainOrder, branchOrder] = [orderOf('main'), orderOf('branch')];
  const sameOrder = mainOrder.every((row, i) => row === branchOrder[i]);
  // different records moved into orders that differ: the rows' merge combines the moves, a
  // record both added kept once, Main's
  if (!sameOrder && !both.length) {
    for (const row of addedByBoth(input, 'main')) plan.dropped.branch.add(row);
    return plan;
  }
  let winner: Side = 'main';
  if (!sameOrder) {
    // the stretch where the orders differ, in each side's rows
    let from = 0;
    while (from < mainOrder.length && mainOrder[from] === branchOrder[from]) from++;
    let to = mainOrder.length - 1;
    while (to > from && mainOrder[to] === branchOrder[to]) to--;
    const stretch = (order: number[], side: Side) =>
      order.slice(from, to + 1).map((row) => placeOf(side, row) ?? 0);
    const conflict = rowOrderConflict({
      sheetName: input.sheetName,
      base,
      main: { sheet: sheets.main, rows: stretch(mainOrder, 'main') },
      branch: { sheet: sheets.branch, rows: stretch(branchOrder, 'branch') },
    });
    winner = log.decide(conflict, 'main') === 'branch' ? 'branch' : 'main';
  }
  const loser = other(winner);
  for (const row of addedByBoth(input, winner)) plan.dropped[loser].add(row);
  // one order, the winner's (in the same order, Main's arrangement of it): the loser's moves go,
  // its edits laid on the winner's rows
  const undo = [...moves[loser].keys()].filter((row) => !handled.has(row));
  for (const row of undo) {
    const move = moves[loser].get(row);
    if (!move) continue;
    plan.dropped[loser].add(move.row);
    plan.undone[loser].add(row);
    const at = placeOf(winner, row);
    if (at === null) continue;
    // moved by the loser alone: the row it deleted stays, as the winner has it
    if (!moves[winner].has(row)) plan.kept[loser].add(row);
    if (move.edited)
      plan.lays.push({ onto: winner, ontoRow: at, from: loser, fromRow: move.row, baseRow: row });
  }
  return plan;
}

/**
 * The cells of `lay` to write: each column (on the starting point's sheet)
 * where the laying side changed the record, and the side laid on did not or
 * changed it differently (`clash`: asked).
 */
export function laidColumns(
  lay: Lay,
  base: SheetModel,
  sheets: Record<Side, SheetModel>,
  cols: Record<Side, readonly AlignPair[]>,
): Array<{ baseCol: number; fromCol: number; ontoCol: number; clash: boolean }> {
  const columns = { main: partners(cols.main), branch: partners(cols.branch) };
  const out: Array<{ baseCol: number; fromCol: number; ontoCol: number; clash: boolean }> = [];
  for (let c = 1; c <= base.colCount; c++) {
    const [fromCol, ontoCol] = [columns[lay.from].get(c), columns[lay.onto].get(c)];
    if (!fromCol || !ontoCol) continue;
    const was = cellText(base.cells[`${lay.baseRow}:${c}`]);
    const laid = cellText(sheets[lay.from].cells[`${lay.fromRow}:${fromCol}`]);
    const there = cellText(sheets[lay.onto].cells[`${lay.ontoRow}:${ontoCol}`]);
    if (laid !== was && laid !== there)
      out.push({ baseCol: c, fromCol, ontoCol, clash: there !== was });
  }
  return out;
}
