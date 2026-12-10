/**
 * Merging the rows (or columns) of one sheet: which lines the result has, in
 * which order, and where each came from.
 *
 * Lines inserted by either side go into the gap between the same two lines of
 * the starting point, Main's first; a line both sides inserted with the same
 * content appears once. A line one side deleted is dropped unless the other
 * side edited it, which is a conflict.
 */
import type { AlignPair } from '../common/align';
import type { ConflictLog } from '../common/conflicts';
import {
  lineCutsSpanConflict,
  lineDeleteEditConflict,
  lineReplaceConflict,
  type Axis,
  type Span,
} from './conflicts';
import { canonicalFormula } from './formula';
import { colLabel, rowLabel } from './labels';
import type { Origin, Side } from './plan';
import { cellsOnLine, type SheetModel } from './types';
import { valueToString } from './values';

/** Joins the cells of a line into one comparable string. */
const LINE_SEPARATOR = '\u0001';
/** Separates a cell's position from its content in that string. */
const POSITION_SEPARATOR = '\u0002';

export interface AxisMergeInput {
  axis: Axis;
  /** the merged sheet's name */
  sheetName: string;
  base: SheetModel;
  main: SheetModel;
  branch: SheetModel;
  /** alignment of the starting point's lines with each side's */
  mainPairs: AlignPair[];
  branchPairs: AlignPair[];
  /** lines of the starting point (1-based) whose content each side edited */
  editedByMain: Set<number>;
  editedByBranch: Set<number>;
  /** each side's array formulas and data tables, as the starting point's lines they cover */
  spansOfMain?: Span[];
  spansOfBranch?: Span[];
}

/** A line whose deletion would cut an array formula or a data table, and whose it is. */
type Cuts = Map<number, { span: Span; owner: Side }>;

/** The lines one side deleted from a span of the other's, where it did not delete the whole span. */
function cutLines(input: AxisMergeInput, main: SideLayout, branch: SideLayout): Cuts {
  const cuts: Cuts = new Map();
  const sides: Array<[Side, Span[] | undefined, SideLayout]> = [
    ['main', input.spansOfMain, branch],
    ['branch', input.spansOfBranch, main],
  ];
  for (const [owner, spans, deleter] of sides)
    for (const span of spans ?? []) {
      const deleted = span.lines.filter((line) => !deleter.positionOf[line]);
      if (deleted.length && deleted.length < span.lines.length)
        for (const line of deleted) cuts.set(line, { span, owner });
    }
  return cuts;
}

export interface AxisMergeResult {
  origins: Origin[];
  inserted: number;
  deleted: number;
}

/** One side's lines seen from the starting point. */
interface SideLayout {
  /** base position -> this side's position (0 when this side deleted the line) */
  positionOf: number[];
  /** base position of the line that follows the gap -> lines this side inserted there, in order */
  insertedBefore: Map<number, number[]>;
}

function sideLayout(pairs: AlignPair[], baseLength: number): SideLayout {
  const positionOf = Array.from({ length: baseLength + 2 }, () => 0);
  const insertedBefore = new Map<number, number[]>();
  let nextBase = baseLength + 1;
  for (let i = pairs.length - 1; i >= 0; i--) {
    const pair = pairs[i];
    if (pair.a !== null) {
      nextBase = pair.a + 1;
      if (pair.b !== null) positionOf[pair.a + 1] = pair.b + 1;
    } else {
      // collected backwards and reversed once below: adding at the front would copy the list each time
      const list = insertedBefore.get(nextBase);
      if (list) list.push(pair.b + 1);
      else insertedBefore.set(nextBase, [pair.b + 1]);
    }
  }
  for (const list of insertedBefore.values()) list.reverse();
  return { positionOf, insertedBefore };
}

/**
 * A line's content as one string, to recognise the same line inserted on both
 * sides: each cell with content, with its position along the line. Two lines
 * give the same string exactly when every position holds the same content.
 * Built from the line's cells, never from its positions: a row reaching column
 * XFD has 16,384.
 */
function lineText(sheet: SheetModel, axis: Axis, index: number): string {
  const parts: string[] = [];
  for (const cell of cellsOnLine(sheet, axis, index)) {
    const text = cell.formula ? '=' + canonicalFormula(cell.formula) : valueToString(cell.value);
    if (text) parts.push(`${axis === 'row' ? cell.c : cell.r}${POSITION_SEPARATOR}${text}`);
  }
  return parts.join(LINE_SEPARATOR);
}

/** The lines both sides inserted into one gap, Main's first, with lines inserted twice paired up. */
function insertedLines(
  input: AxisMergeInput,
  mainLines: number[],
  branchLines: number[],
): Origin[] {
  const out: Origin[] = [];
  const pairedBranchLines = new Set<number>();
  // the draft's lines by content, each list in the draft's order: a line pairs with the first unpaired twin
  const branchByText = new Map<string, number[]>();
  for (const branchLine of branchLines) {
    const text = lineText(input.branch, input.axis, branchLine);
    const twins = branchByText.get(text);
    if (twins) twins.push(branchLine);
    else branchByText.set(text, [branchLine]);
  }
  for (const mainLine of mainLines) {
    const twin = branchByText.get(lineText(input.main, input.axis, mainLine))?.shift();
    if (twin === undefined) out.push({ main: mainLine });
    else {
      pairedBranchLines.add(twin);
      out.push({ main: mainLine, branch: twin });
    }
  }
  for (const branchLine of branchLines)
    if (!pairedBranchLines.has(branchLine)) out.push({ branch: branchLine });
  return out;
}

/** The draft's inserted lines in its own order, each with its twin of Main's when it has one. */
function inBranchOrder(origins: Origin[], branchLines: number[]): Origin[] {
  const byLine = new Map(
    origins.flatMap((origin) =>
      origin.branch === undefined ? [] : [[origin.branch, origin] as const],
    ),
  );
  return branchLines.map((line) => byLine.get(line) ?? { branch: line });
}

/** Whether a line of the starting point stays in the result. */
function keepsLine(
  input: AxisMergeInput,
  log: ConflictLog,
  basePosition: number,
  mainPosition: number,
  branchPosition: number,
  cuts: Cuts,
): boolean {
  if (!mainPosition && !branchPosition) return false;
  if (mainPosition && branchPosition) return true;
  const deletedBy: Side = mainPosition ? 'branch' : 'main';
  const label =
    input.axis === 'row'
      ? rowLabel(input.base, basePosition)
      : colLabel(input.base, basePosition, input.base.rowCount + 1);
  const cut = cuts.get(basePosition);
  if (cut) {
    const line = { ...input, basePosition, mainPosition, branchPosition, deletedBy, label };
    log.decide(lineCutsSpanConflict({ ...line, ...cut }), 'keep');
    return true;
  }
  const editedByOther =
    deletedBy === 'main'
      ? input.editedByBranch.has(basePosition)
      : input.editedByMain.has(basePosition);
  if (!editedByOther) return false;
  const conflict = lineDeleteEditConflict({
    ...input,
    basePosition,
    mainPosition,
    branchPosition,
    deletedBy,
    label,
  });
  return log.decide(conflict, 'delete') === 'keep';
}

/**
 * Where both sides replaced lines in one place: from `start`, the run of
 * lines either side deleted, when a line in it was deleted by both or one
 * side's new lines sit inside the other's deleted run, and both brought new
 * lines of their own. The two versions of the run cannot both be kept.
 */
function replacedRegion(
  input: AxisMergeInput,
  main: SideLayout,
  branch: SideLayout,
  start: number,
  baseLength: number,
): { end: number; mainLines: number[]; branchLines: number[] } | null {
  let end = start;
  while (end <= baseLength && (!main.positionOf[end] || !branch.positionOf[end])) end++;
  if (end === start) return null;
  const gaps = Array.from({ length: end - start + 1 }, (_, i) => start + i);
  const deletedBy = (side: SideLayout, line: number) =>
    line >= start && line < end && !side.positionOf[line];
  // a side's new lines at a gap strictly inside the other's deleted run
  const inside = (side: SideLayout, other: SideLayout) =>
    gaps.some(
      (gap) => side.insertedBefore.has(gap) && deletedBy(other, gap - 1) && deletedBy(other, gap),
    );
  const touched =
    gaps.some((line) => deletedBy(main, line) && deletedBy(branch, line)) ||
    inside(main, branch) ||
    inside(branch, main);
  if (!touched) return null;
  const mainLines = gaps.flatMap((at) => main.insertedBefore.get(at) ?? []);
  const branchLines = gaps.flatMap((at) => branch.insertedBefore.get(at) ?? []);
  const inserted = insertedLines(input, mainLines, branchLines);
  const mainOwn = inserted.some((origin) => origin.branch === undefined);
  const branchOwn = inserted.some((origin) => origin.main === undefined);
  return mainOwn && branchOwn ? { end, mainLines, branchLines } : null;
}

/** The lines of the merged sheet along one axis, with where each came from. */
export function mergeAxis(input: AxisMergeInput, log: ConflictLog): AxisMergeResult {
  const baseLength = input.axis === 'row' ? input.base.rowCount : input.base.colCount;
  const main = sideLayout(input.mainPairs, baseLength);
  const branch = sideLayout(input.branchPairs, baseLength);
  const cuts = cutLines(input, main, branch);
  const origins: Origin[] = [];
  let inserted = 0;
  let deleted = 0;
  const insertedAt = (at: number, winner: Side): Origin[] => {
    const mainLines = main.insertedBefore.get(at) ?? [];
    const branchLines = branch.insertedBefore.get(at) ?? [];
    const here = insertedLines(input, mainLines, branchLines);
    return winner === 'main'
      ? here.filter((origin) => origin.main !== undefined)
      : inBranchOrder(here, branchLines);
  };
  for (let start = 1; start <= baseLength + 1; start++) {
    const region = replacedRegion(input, main, branch, start, baseLength);
    let gap = start;
    if (region) {
      // both replaced the same lines, differently: one side's version of them, never both
      const conflict = lineReplaceConflict({ ...input, from: start, to: region.end, ...region });
      const winner: Side = log.decide(conflict, 'main') === 'branch' ? 'branch' : 'main';
      const kept = winner === 'main' ? main : branch;
      for (; gap < region.end; gap++) {
        const here = insertedAt(gap, winner);
        origins.push(...here);
        inserted += here.length;
        if (!kept.positionOf[gap]) {
          deleted++;
          continue;
        }
        origins.push({
          base: gap,
          main: main.positionOf[gap] || undefined,
          branch: branch.positionOf[gap] || undefined,
        });
      }
      const here = insertedAt(gap, winner);
      origins.push(...here);
      inserted += here.length;
    } else {
      // lines both sides deleted from here on, and the gaps around them
      while (gap <= baseLength && !main.positionOf[gap] && !branch.positionOf[gap]) gap++;
      deleted += gap - start;
      const gaps = Array.from({ length: gap - start + 1 }, (_, i) => start + i);
      const here = insertedLines(
        input,
        gaps.flatMap((at) => main.insertedBefore.get(at) ?? []),
        gaps.flatMap((at) => branch.insertedBefore.get(at) ?? []),
      );
      origins.push(...here);
      inserted += here.length;
    }
    start = gap;
    if (gap > baseLength) break;
    const mainPosition = main.positionOf[gap];
    const branchPosition = branch.positionOf[gap];
    if (!keepsLine(input, log, gap, mainPosition, branchPosition, cuts)) {
      deleted++;
      continue;
    }
    origins.push({
      base: gap,
      main: mainPosition || undefined,
      branch: branchPosition || undefined,
    });
  }
  return { origins, inserted, deleted };
}
