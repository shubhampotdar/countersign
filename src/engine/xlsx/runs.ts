/**
 * Runs: adjacent cells that changed the same way, shown as one entry. A
 * growth formula rewritten across 120 months is one run "B7:DQ7", not 120
 * lines; a column of formulas typed over with numbers is one run.
 */
import { toA1 } from './a1';
import { CHANGE_TYPE_ORDER, type CellChange, type CellSnapshot, type ChangeType } from './classify';
import { relativeSignature } from './formula';
import { colLabel, rowLabel } from './labels';
import { cellKey, type SheetModel } from './types';

/** Adjacent changed cells that changed the same way. Coordinates are in the new sheet. */
export interface ChangeRun {
  type: ChangeType;
  hardcoded?: boolean;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
  range: string;
  count: number;
  label?: string;
  /** index of the run's first cell in SheetDiff.changes */
  first: number;
}

const NEIGHBOURS: Array<[number, number]> = [
  [0, 1],
  [0, -1],
  [1, 0],
  [-1, 0],
];

function relativeFormula(cell: CellSnapshot | undefined, r: number, c: number): string {
  return cell?.formula ? relativeSignature(cell.formula, r, c) : '∅';
}

/**
 * What makes two adjacent changes "the same change": the same formula in
 * relative terms before and after, the same typed value, the same number
 * format change. Every recalculated cell is the same change.
 */
function runKey(change: CellChange): string {
  switch (change.type) {
    case 'formula': {
      const before = relativeFormula(change.before, change.oldR, change.oldC);
      if (change.hardcoded) return `H|${before}`;
      return `F|${before}→${relativeFormula(change.after, change.newR, change.newC)}`;
    }
    case 'input':
      return `I|${change.before?.text ?? ''}→${change.after?.text ?? ''}`;
    case 'format':
      return `S|${change.before?.numFmt ?? ''}→${change.after?.numFmt ?? ''}`;
    case 'recalc':
      return 'R';
    default:
      throw new Error(
        `A change of type ${JSON.stringify((change as { type?: unknown }).type)} is not one the runs know.`,
      );
  }
}

/** The changes connected to `start` through neighbours with the same run key (indices into `changes`). */
function connectedBlock(
  start: number,
  changes: CellChange[],
  keys: string[],
  indexAt: Map<string, number>,
  seen: Uint8Array,
): number[] {
  const block: number[] = [];
  const stack = [start];
  seen[start] = 1;
  for (let current = stack.pop(); current !== undefined; current = stack.pop()) {
    block.push(current);
    const { newR, newC } = changes[current];
    for (const [dr, dc] of NEIGHBOURS) {
      const next = indexAt.get(cellKey(newR + dr, newC + dc));
      if (next !== undefined && !seen[next] && keys[next] === keys[current]) {
        seen[next] = 1;
        stack.push(next);
      }
    }
  }
  return block;
}

function fillsBoundingBox(block: number[], changes: CellChange[]): boolean {
  let minR = Infinity;
  let maxR = 0;
  let minC = Infinity;
  let maxC = 0;
  for (const i of block) {
    minR = Math.min(minR, changes[i].newR);
    maxR = Math.max(maxR, changes[i].newR);
    minC = Math.min(minC, changes[i].newC);
    maxC = Math.max(maxC, changes[i].newC);
  }
  return block.length === (maxR - minR + 1) * (maxC - minC + 1);
}

/** Split a block into unbroken segments along rows (`byRow`) or along columns. */
function lineSegments(block: number[], changes: CellChange[], byRow: boolean): number[][] {
  const lines = new Map<number, number[]>();
  for (const i of block) {
    const line = byRow ? changes[i].newR : changes[i].newC;
    const list = lines.get(line);
    if (list) list.push(i);
    else lines.set(line, [i]);
  }
  const along = (i: number): number => (byRow ? changes[i].newC : changes[i].newR);
  const segments: number[][] = [];
  for (const list of lines.values()) {
    list.sort((x, y) => along(x) - along(y));
    let segment: number[] = [];
    for (const i of list) {
      const previous = segment.at(-1);
      if (previous !== undefined && along(i) !== along(previous) + 1) {
        segments.push(segment);
        segment = [];
      }
      segment.push(i);
    }
    if (segment.length) segments.push(segment);
  }
  return segments;
}

function toRun(block: number[], changes: CellChange[], sheet: SheetModel): ChangeRun {
  block.sort((x, y) => changes[x].newR - changes[y].newR || changes[x].newC - changes[y].newC);
  const first = changes[block[0]];
  const last = changes[block[block.length - 1]];
  const r1 = first.newR;
  const c1 = first.newC;
  const r2 = last.newR;
  const c2 = last.newC;
  let label = first.label;
  // a run along a row is named by the row; one down a column by its header
  if (block.length > 1 && r1 === r2) label = rowLabel(sheet, r1, c1) ?? first.label;
  else if (block.length > 1 && c1 === c2)
    label = colLabel(sheet, c1, r1) ?? rowLabel(sheet, r1, c1) ?? first.label;
  return {
    type: first.type,
    hardcoded: first.hardcoded,
    r1,
    c1,
    r2,
    c2,
    range: block.length === 1 ? first.newAddr : `${toA1(r1, c1)}:${toA1(r2, c2)}`,
    count: block.length,
    label,
    first: block[0],
  };
}

/**
 * Group changes into runs: connected blocks of adjacent cells with the same
 * run key. A block that fills its bounding rectangle is one run; any other
 * shape is split into row or column segments, whichever gives fewer runs.
 */
export function groupRuns(changes: CellChange[], sheet: SheetModel): ChangeRun[] {
  const keys = changes.map(runKey);
  const indexAt = new Map<string, number>();
  changes.forEach((change, i) => indexAt.set(cellKey(change.newR, change.newC), i));
  const seen = new Uint8Array(changes.length);
  const runs: ChangeRun[] = [];
  for (let i = 0; i < changes.length; i++) {
    if (seen[i]) continue;
    const block = connectedBlock(i, changes, keys, indexAt, seen);
    if (fillsBoundingBox(block, changes)) {
      runs.push(toRun(block, changes, sheet));
      continue;
    }
    const byRows = lineSegments(block, changes, true);
    const byCols = lineSegments(block, changes, false);
    for (const segment of byRows.length <= byCols.length ? byRows : byCols)
      runs.push(toRun(segment, changes, sheet));
  }
  runs.sort(
    (p, q) => p.r1 - q.r1 || p.c1 - q.c1 || CHANGE_TYPE_ORDER[p.type] - CHANGE_TYPE_ORDER[q.type],
  );
  return runs;
}
