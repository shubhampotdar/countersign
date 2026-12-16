/**
 * Three-way merge of workbooks: base (common starting point), main, branch (draft).
 *
 * Structure first, then cells:
 *  - sheets: added/removed/renamed on either side; delete-vs-edit and
 *    rename-vs-rename are conflicts (this file);
 *  - rows/columns: insertions from both sides are interleaved at their position
 *    relative to base rows; a deletion on one side wins unless the other side
 *    edited that row/column, which is a conflict (merge-axis.ts);
 *  - cells: compared in merged coordinates (formulas rewritten for every
 *    structural change on both sides). One side changed -> take it; both changed
 *    to the same thing -> take it; both changed differently -> conflict
 *    (merge-cells.ts).
 *
 * Cached values are recalculated afterwards (see recalc.ts).
 */
import type { AlignPair } from '../common/align';
import { ConflictLog, typedText } from '../common/conflicts';
import { must } from '../common/must';
import type { MergeConflict, Resolutions } from '../types';
import { sheetSimilarity, type SheetAlignment } from './align';
import { buildDiffContext, diffWorkbooks, type DiffContext, type WorkbookDiff } from './diff';
import {
  describeCell,
  READING_CHOSEN,
  READING_OTHER,
  rowReadingConflict,
  type ReadingLanding,
  sheetAddAddConflict,
  sheetDeleteEditConflict,
  sheetRenameConflict,
  type Span,
} from './conflicts';
import { parseRange, toA1 } from './a1';
import { movedWithNames, type RowDispute } from './readings';
import { spanRanges } from './spans';
import { mergeAxis } from './merge-axis';
import { mergeCells, type ChangedCells } from './merge-cells';
import { runReads } from './formula';
import {
  axisMapFromOrigins,
  sequentialOrigins,
  type MergePlan,
  type Origin,
  type PlanSheet,
  type Side,
  type SourceSide,
} from './plan';
import { calibrationsFor, changedFromMain } from './changed';
import { mergeItems } from './items-merge';
import { tableNaming, type AddedRename } from './renames';
import { notRecalculatedNotice, recalcModel } from './recalc';
import {
  cellKey,
  cellsOnLine,
  getCell,
  isEmptyCell,
  type Pos,
  type SheetModel,
  type TableRange,
  type Workbook,
  type WorkbookModel,
} from './types';
import type { AxisMap } from './formula';
import { bothFormattedNotices, formattedExtent, mergeFormats } from './cell-format';

export interface MergeResult {
  model: WorkbookModel;
  plan: MergePlan;
  conflicts: MergeConflict[];
  unresolved: MergeConflict[];
  stats: {
    fromMain: number;
    fromBranch: number;
    both: number;
    rowsInserted: number;
    rowsDeleted: number;
  };
  /** cells (merged coordinates) whose content each side changed, for interaction warnings */
  changedBy: ChangedCells;
  diffMain: WorkbookDiff;
  diffBranch: WorkbookDiff;
  /** the alignments behind those diffs, for the self-check to reuse */
  contexts?: { main: DiffContext; branch: DiffContext };
  /**
   * Plain sentences about work the merge did not do, when there are any:
   * RECALC_SKIPPED, RECALC_TOO_MUCH_TEXT or RECALC_FAILED (recalc.ts) when the
   * merged formulas were not recalculated, so their values are the ones each
   * side had; and a sentence when rows or columns were lined up by position
   * because comparing them all would take too long (`coarseMergeNotice`).
   */
  notices?: string[];
}

/**
 * One sentence when either side's alignment paired some rows or columns by
 * position (its work budget ran out), naming how many of base's sheets.
 */
function coarseMergeNotice(base: WorkbookModel, ...contexts: DiffContext[]): string | undefined {
  const sheets = new Set<number>();
  for (const context of contexts)
    for (const [index, alignment] of context.alignments) if (alignment.coarse) sheets.add(index);
  if (!sheets.size) return undefined;
  const where =
    sheets.size === 1 ? `“${base.sheets[[...sheets][0]].name}”` : `${sheets.size} sheets`;
  return `Some rows or columns of ${where} were lined up by position rather than by content, because comparing them all would take too long, so the merge may have paired rows or columns that do not belong together. Check ${sheets.size === 1 ? 'that sheet' : 'those sheets'} in the merged file.`;
}

export interface MergeOptions {
  recalc?: boolean;
}

/**
 * A sheet of the result before its rows and columns are merged. `order` sorts
 * the sheets: Main's sheets keep Main's positions, the draft's new sheets go
 * right after their neighbour in the draft.
 */
interface PendingSheet {
  name: string;
  kind: PlanSheet['kind'];
  baseIndex?: number;
  mainIndex?: number;
  branchIndex?: number;
  order: number;
}

/** Sort position between two whole positions: right after (or, negated, before) a neighbour. */
const BETWEEN = 0.5;

/**
 * Sort position of a sheet Main deleted and the merge kept with the draft's
 * edits: after Main's sheets, in the starting point's order.
 */
const AFTER_MAIN_SHEETS = 1000;

/** What the merge needs from comparing the starting point with one side. */
interface SideDiff {
  workbook: WorkbookModel;
  context: DiffContext;
  diff: WorkbookDiff;
}

/** A side's diff from the starting point; `givenRows`: sheets whose row pairing was decided. */
function sideOf(
  base: WorkbookModel,
  workbook: WorkbookModel,
  givenRows?: ReadonlyMap<number, AlignPair[]>,
): SideDiff {
  const context = buildDiffContext(base, workbook, givenRows);
  return { workbook, context, diff: diffWorkbooks(base, workbook, context) };
}

/**
 * Each side's rows that read two ways about equally (readings.ts) where the
 * other side edited a disputed row: a conflict naming both readings. A side
 * whose other reading was chosen is compared again with that pairing.
 */
function readingsDecided(
  base: WorkbookModel,
  sides: { main: SideDiff; branch: SideDiff },
  log: ConflictLog,
): { main: SideDiff; branch: SideDiff } {
  const out = { ...sides };
  for (const side of ['main', 'branch'] as const) {
    const own = sides[side];
    const other = sides[side === 'main' ? 'branch' : 'main'];
    const given = new Map<number, AlignPair[]>();
    for (const [baseIndex, alignment] of own.context.alignments) {
      const otherIndex = sideIndex(other, baseIndex);
      const ownIndex = sideIndex(own, baseIndex);
      if (!alignment.disputes || otherIndex === null || ownIndex === null) continue;
      const baseSheet = base.sheets[baseIndex];
      const edited = editedLines(other, baseSheet.name, 'row');
      for (const dispute of alignment.disputes) {
        const hit = dispute.rows.filter((row) => edited.has(row));
        if (!hit.length) continue;
        const mainIndex = side === 'main' ? ownIndex : otherIndex;
        const conflict = rowReadingConflict({
          sheetName: sides.main.workbook.sheets[mainIndex].name,
          base: baseSheet,
          side,
          sideSheet: own.workbook.sheets[ownIndex],
          otherSheet: other.workbook.sheets[otherIndex],
          dispute,
          edited: hit,
          landings: landingsOf(other, baseSheet.name, hit, alignment, dispute),
        });
        const decided = log.decide(conflict, READING_CHOSEN[dispute.reading]);
        // one reading per sheet: the first disputed stretch decided the other way is the one compared again
        if (decided !== READING_OTHER[dispute.reading] || given.has(baseIndex)) continue;
        if (dispute.reading === 'shift') given.set(baseIndex, dispute.other);
        else {
          // the records moved: the one the other side edited stays paired with its new row
          const [first, last] = dispute.rows;
          const keep = hit.includes(last) ? last : first;
          given.set(baseIndex, movedWithNames(alignment.rows, first - 1, last - 1, keep - 1));
        }
      }
    }
    if (given.size) out[side] = sideOf(base, own.workbook, given);
  }
  return out;
}

/** Each old line (1-based) to its new line, or null where it was deleted. */
function partnersOf(pairs: AlignPair[]): Map<number, number | null> {
  const out = new Map<number, number | null>();
  for (const pair of pairs)
    if (pair.a !== null) out.set(pair.a + 1, pair.b === null ? null : pair.b + 1);
  return out;
}

/**
 * Where each of the other side's edits in the disputed rows lands under each
 * reading: the cell at the starting point and what the other side put in it,
 * and the row (1-based, on the side read two ways) it goes to with its record
 * ('follow') or stays on ('stay').
 */
function landingsOf(
  other: SideDiff,
  baseName: string,
  rows: number[],
  alignment: SheetAlignment,
  dispute: RowDispute,
): ReadingLanding[] {
  const chosen = alignment.rows;
  const columns = partnersOf(alignment.cols);
  const [inChosen, inOther] = [partnersOf(chosen), partnersOf(dispute.other)];
  // swapped names: each record now stands on the row the other's name was paired with
  const [first, last] = dispute.rows;
  const moved = new Map([
    [first, inChosen.get(last) ?? null],
    [last, inChosen.get(first) ?? null],
  ]);
  const [follow, stay] = dispute.reading === 'shift' ? [inChosen, inOther] : [moved, inChosen];
  const sheetDiff = sheetDiffFor(other, baseName);
  const sheet =
    sheetDiff?.newIndex === undefined ? null : other.workbook.sheets[sheetDiff.newIndex];
  const wanted = new Set(rows);
  const out: ReadingLanding[] = [];
  for (const change of sheetDiff?.changes ?? []) {
    if (change.type === 'recalc' || !wanted.has(change.oldR)) continue;
    const cell = sheet ? getCell(sheet, change.newR, change.newC) : undefined;
    const shown = describeCell(cell);
    out.push({
      edit: `${toA1(change.oldR, change.oldC)} (${shown.formula ?? shown.text})`,
      follow: follow.get(change.oldR) ?? null,
      stay: stay.get(change.oldR) ?? null,
      column: columns.get(change.oldC) ?? change.oldC,
      shown: shown.formula ?? shown.text,
      ...(cell?.formula ? { formula: cell.formula } : {}),
      fromRow: change.newR,
    });
  }
  return out;
}

function sideIndex(side: SideDiff, baseIndex: number): number | null {
  return side.context.match.pairs.find((pair) => pair.a === baseIndex)?.b ?? null;
}

function sheetDiffFor(
  side: SideDiff,
  baseName: string,
): WorkbookDiff['sheets'][number] | undefined {
  return side.diff.sheets.find((sheet) => sheet.oldName === baseName);
}

/** Whether a side renamed the sheet or changed anything in it a person typed (recalculation aside). */
function editedSheet(side: SideDiff, baseName: string): boolean {
  const sheetDiff = sheetDiffFor(side, baseName);
  if (!sheetDiff) return false;
  if (sheetDiff.status === 'renamed') return true;
  const counts = sheetDiff.counts;
  const cells = counts.input + counts.formula + counts.format;
  const lines = counts.rowsInserted + counts.rowsDeleted + counts.colsInserted + counts.colsDeleted;
  return cells + lines > 0;
}

/** Plans which sheets the result has, in which order, under which names. */
class SheetPlanner {
  readonly pending: PendingSheet[] = [];

  constructor(
    private readonly base: WorkbookModel,
    private readonly main: SideDiff,
    private readonly branch: SideDiff,
    private readonly log: ConflictLog,
  ) {}

  plan(): PendingSheet[] {
    this.base.sheets.forEach((_, baseIndex) => this.planBaseSheet(baseIndex));
    for (const pair of this.main.context.match.pairs) {
      if (pair.a !== null) continue;
      const name = this.main.workbook.sheets[pair.b].name;
      this.pending.push({ name, kind: 'main', mainIndex: pair.b, order: pair.b });
    }
    for (const pair of this.branch.context.match.pairs)
      if (pair.a === null) this.planBranchAddition(pair.b);
    this.pending.sort((x, y) => x.order - y.order);
    return this.pending;
  }

  /** A sheet of the starting point: kept, deleted, renamed, or a conflict about one of those. */
  private planBaseSheet(baseIndex: number): void {
    const mainIndex = sideIndex(this.main, baseIndex);
    const branchIndex = sideIndex(this.branch, baseIndex);
    if (mainIndex === null) {
      if (branchIndex !== null) this.planOneSidedDeletion(baseIndex, 'branch', branchIndex);
      return;
    }
    if (branchIndex === null) {
      this.planOneSidedDeletion(baseIndex, 'main', mainIndex);
      return;
    }
    const baseName = this.base.sheets[baseIndex].name;
    const mainName = this.main.workbook.sheets[mainIndex].name;
    const branchName = this.branch.workbook.sheets[branchIndex].name;
    let name = mainName !== baseName ? mainName : branchName;
    if (mainName !== baseName && branchName !== baseName && mainName !== branchName) {
      const choice = this.log.decide(sheetRenameConflict(baseName, mainName, branchName), 'main');
      const typed = typedText(choice);
      if (choice === 'branch') name = branchName;
      else if (typed !== undefined) name = typed || mainName;
      else name = mainName;
    }
    this.pending.push({
      name,
      kind: 'three-way',
      baseIndex,
      mainIndex,
      branchIndex,
      order: mainIndex,
    });
  }

  /** One side deleted the sheet: it goes, unless the other side edited it and the decision is to keep it. */
  private planOneSidedDeletion(baseIndex: number, keptBy: Side, keptIndex: number): void {
    const baseName = this.base.sheets[baseIndex].name;
    const keeper = keptBy === 'main' ? this.main : this.branch;
    if (!editedSheet(keeper, baseName)) return;
    const deletedBy: Side = keptBy === 'main' ? 'branch' : 'main';
    const choice = this.log.decide(sheetDeleteEditConflict(baseName, deletedBy), 'delete');
    if (choice !== 'keep') return;
    this.pending.push({
      name: keeper.workbook.sheets[keptIndex].name,
      kind: keptBy,
      mainIndex: keptBy === 'main' ? keptIndex : undefined,
      branchIndex: keptBy === 'branch' ? keptIndex : undefined,
      order: keptBy === 'main' ? keptIndex : AFTER_MAIN_SHEETS + baseIndex,
    });
  }

  /** A sheet the draft added: placed after its neighbour, unless a sheet of that name is already planned. */
  private planBranchAddition(branchIndex: number): void {
    const sheet = this.branch.workbook.sheets[branchIndex];
    const clash = this.pending.find(
      (planned) => planned.name.toLowerCase() === sheet.name.toLowerCase(),
    );
    if (clash) {
      if (clash.kind === 'main') {
        const mainIndex = must(clash.mainIndex, 'a sheet planned from Main has its index');
        // the same sheet added on both sides
        if (sheetSimilarity(this.main.workbook.sheets[mainIndex], sheet) === 1) return;
      }
      const choice = this.log.decide(sheetAddAddConflict(sheet.name), 'main');
      if (choice === 'branch') {
        clash.kind = 'branch';
        clash.mainIndex = undefined;
        clash.branchIndex = branchIndex;
      }
      return;
    }
    const previousName = branchIndex > 0 ? this.branch.workbook.sheets[branchIndex - 1].name : '';
    const previous = previousName
      ? this.pending.find(
          (planned) => planned.branchIndex === branchIndex - 1 || planned.name === previousName,
        )
      : undefined;
    this.pending.push({
      name: sheet.name,
      kind: 'branch',
      branchIndex,
      order: previous ? previous.order + BETWEEN : -BETWEEN,
    });
  }
}

/** A side's last line (1-based) holding one of the starting point's; 0 when none. */
function lastPaired(pairs: AlignPair[]): number {
  let last = 0;
  for (const pair of pairs)
    if (pair.a !== null && pair.b !== null) last = Math.max(last, pair.b + 1);
  return last;
}

/** Base rows (or columns) whose content a side edited, recalculation aside. */
function editedLines(side: SideDiff, baseName: string, axis: 'row' | 'col'): Set<number> {
  const sheetDiff = must(sheetDiffFor(side, baseName), 'a sheet on all three sides has a diff');
  const edited = sheetDiff.changes.filter((change) => change.type !== 'recalc');
  return new Set(edited.map((change) => (axis === 'row' ? change.oldR : change.oldC)));
}

/**
 * The starting point's lines (1-based) holding a cell the side wrote in a
 * line it inserted across them: a cell in a row the draft added is an edit
 * of its column, so Main's deleting that column is a conflict, not a loss
 * (a sheet Main emptied reads as its rows and its columns deleted).
 */
function filledLines(
  sideSheet: SheetModel,
  alignment: SheetAlignment,
  axis: 'row' | 'col',
): Set<number> {
  const across = axis === 'col' ? alignment.rows : alignment.cols;
  const along = axis === 'col' ? alignment.cols : alignment.rows;
  const inserted = new Set<number>();
  for (const pair of across) if (pair.a === null && pair.b !== null) inserted.add(pair.b + 1);
  if (!inserted.size) return new Set();
  const back = new Map<number, number>();
  for (const pair of along)
    if (pair.a !== null && pair.b !== null) back.set(pair.b + 1, pair.a + 1);
  const out = new Set<number>();
  for (const cell of Object.values(sideSheet.cells)) {
    if (!inserted.has(axis === 'col' ? cell.r : cell.c) || isEmptyCell(cell)) continue;
    const line = back.get(axis === 'col' ? cell.c : cell.r);
    if (line !== undefined) out.add(line);
  }
  return out;
}

/** A side's lines back to the starting point's. */
function linesBack(map: AxisMap, count: number): Map<number, number> {
  const lines = new Map<number, number>();
  for (let line = 1; line <= count; line++) {
    const moved = map.get(line);
    if (moved !== null) lines.set(moved, line);
  }
  return lines;
}

/**
 * The starting point's lines on which a side added, changed or removed a cell
 * note: a note edited on a row the other side deleted is an edit the deletion
 * would lose, so it is a conflict, as an edited cell there is.
 */
function noteLines(
  side: SideDiff,
  baseSheet: SheetModel,
  sideSheet: SheetModel,
  axis: 'row' | 'col',
): Set<number> {
  const out = new Set<number>();
  const baseNotes = baseSheet.notes ?? {};
  const sideNotes = sideSheet.notes ?? {};
  if (!Object.keys(baseNotes).length && !Object.keys(sideNotes).length) return out;
  const transform = side.context.transforms.get(baseSheet.name.toLowerCase());
  if (!transform) return out;
  const positions = Object.keys(baseNotes).map((key) => key.split(':').map(Number));
  const extent = (index: number, count: number): number =>
    Math.max(count, ...positions.map((at) => at[index]));
  const rowsBack = linesBack(transform.rows, extent(0, baseSheet.rowCount));
  const colsBack = linesBack(transform.cols, extent(1, baseSheet.colCount));
  const seen = new Set<string>();
  for (const [key, text] of Object.entries(baseNotes)) {
    const [r, c] = key.split(':').map(Number);
    const r2 = transform.rows.get(r);
    const c2 = transform.cols.get(c);
    // a note whose line this side deleted is not an edit of it
    if (r2 === null || c2 === null) continue;
    seen.add(cellKey(r2, c2));
    if (sideNotes[cellKey(r2, c2)] !== text) out.add(axis === 'row' ? r : c);
  }
  for (const key of Object.keys(sideNotes)) {
    if (seen.has(key)) continue;
    const [r2, c2] = key.split(':').map(Number);
    const r = rowsBack.get(r2);
    const c = colsBack.get(c2);
    if (r !== undefined && c !== undefined) out.add(axis === 'row' ? r : c);
  }
  return out;
}

const union = (...sets: Array<Set<number>>): Set<number> =>
  new Set(sets.flatMap((set) => [...set]));

/**
 * A side's array formulas and data tables over more than one line, as the
 * starting point's lines they cover: a deletion by the other side of some of
 * those lines and not all would cut one, which Excel refuses.
 */
function spansOf(
  side: SideDiff,
  baseSheet: SheetModel,
  sideSheet: SheetModel,
  axis: 'row' | 'col',
): Span[] {
  const ranges = spanRanges(sideSheet);
  if (!ranges.length) return [];
  const transform = side.context.transforms.get(baseSheet.name.toLowerCase());
  if (!transform) return [];
  const map = axis === 'row' ? transform.rows : transform.cols;
  const count = axis === 'row' ? baseSheet.rowCount : baseSheet.colCount;
  const back = linesBack(map, count);
  const out: Span[] = [];
  for (const { kind, ref } of ranges) {
    const range = parseRange(ref);
    const [from, to] = axis === 'row' ? [range.r1, range.r2] : [range.c1, range.c2];
    if (from === to) continue;
    const lines: number[] = [];
    for (let line = from; line <= to; line++) {
      const at = back.get(line);
      if (at !== undefined) lines.push(at);
    }
    if (lines.length > 1) out.push({ kind, ref, lines });
  }
  return out;
}

/** The first and last merged line (1-based) whose `side` origin is within from..to. */
/**
 * The lines added past the end with, on each, where it has content on the
 * other axis in the result: a range carried through the run reaches the last
 * record in its own span, not a cell typed elsewhere (should 3).
 */
/**
 * The lines with `origins`, and after them the lines past the plan that
 * some side only formats (an empty cell filled yellow below the data).
 * Without them a format there had no place in the merged file (eleventh
 * review, must 5). Each side's line sits where the writers already put a
 * line past the plan (`axisMapFromOrigins`: shifted as the side's last
 * planned line is), so the tail moves nothing.
 */
function withFormattedTail(
  origins: Origin[],
  axis: 'row' | 'col',
  sheets: Record<'base' | Side, SheetModel>,
): Origin[] {
  const sides = ['base', 'main', 'branch'] as const;
  const shift = { base: 0, main: 0, branch: 0 };
  for (const side of sides) {
    const count = axis === 'row' ? sheets[side].rowCount : sheets[side].colCount;
    let last: { from: number; to: number } | undefined;
    origins.forEach((origin, i) => {
      const position = origin[side];
      if (position !== undefined && position <= count && (!last || position > last.from))
        last = { from: position, to: i + 1 };
    });
    shift[side] = last ? last.to - count : count ? origins.length - count : 0;
  }
  const more = Math.max(
    ...sides.map((side) => formattedExtent(sheets[side], axis) + shift[side] - origins.length),
  );
  if (more <= 0) return origins;
  const tail = Array.from({ length: more }, (_, k): Origin => {
    const at = origins.length + k + 1;
    return { base: at - shift.base, main: at - shift.main, branch: at - shift.branch };
  });
  return [...origins, ...tail];
}

function withAcross(
  origins: Origin[],
  crossOrigins: readonly Origin[],
  axis: 'row' | 'col',
  sheets: Record<Side, SheetModel>,
): Origin[] {
  if (!origins.some((origin) => origin.appended)) return origins;
  const cross = {
    main: new Map<number, number>(),
    branch: new Map<number, number>(),
  };
  crossOrigins.forEach((origin, i) => {
    if (origin.main !== undefined) cross.main.set(origin.main, i + 1);
    if (origin.branch !== undefined) cross.branch.set(origin.branch, i + 1);
  });
  return origins.map((origin) => {
    if (!origin.appended) return origin;
    const across: Partial<Record<Side, number[]>> = {};
    for (const side of ['main', 'branch'] as const) {
      const line = origin[side];
      if (line === undefined) continue;
      const at = new Set<number>();
      for (const cell of cellsOnLine(sheets[side], axis, line)) {
        const position = cross[side].get(axis === 'row' ? cell.c : cell.r);
        if (position !== undefined && !isEmptyCell(cell)) at.add(position);
      }
      if (at.size) across[side] = [...at].toSorted((x, y) => x - y);
    }
    return { ...origin, across };
  });
}

/**
 * Lines from..to of `side` in the merged workbook, as the formulas and the
 * table parts move (axisMapFromOrigins): a table a side stretched over its
 * added rows reaches the run's last (should 3).
 */
function spanThrough(
  origins: readonly Origin[],
  side: SourceSide,
  from: number,
  to: number,
  across: readonly [number, number],
): { first: number; last: number } | undefined {
  const length = origins.reduce((most, origin) => Math.max(most, origin[side] ?? 0), 0);
  const map = axisMapFromOrigins([...origins], side, Math.max(length, to));
  const first = map.rangeStart(from, to);
  const last = map.rangeEnd(from, to, across);
  return first === null || last === null ? sideSpan(origins, side, from, to) : { first, last };
}

function sideSpan(
  origins: readonly Origin[],
  side: SourceSide,
  from: number,
  to: number,
): { first: number; last: number } | undefined {
  let first = 0;
  let last = 0;
  origins.forEach((origin, i) => {
    const at = origin[side];
    if (at === undefined || at < from || at > to) return;
    first ||= i + 1;
    last = i + 1;
  });
  return first ? { first, last } : undefined;
}

/** One side's table where it is in the merged workbook, or undefined when the plan does not say. */
function tableThrough(
  table: TableRange,
  side: SourceSide,
  plan: MergePlan,
): TableRange | undefined {
  const named = (planned: MergePlan['sheets'][number]) =>
    side === 'main' ? planned.mainName : side === 'branch' ? planned.branchName : planned.baseName;
  const sheet = plan.sheets.find(
    (planned) => named(planned)?.toLowerCase() === table.sheet.toLowerCase(),
  );
  const plainCols = sheet && sideSpan(sheet.cols, side, table.c1, table.c2);
  const plainRows = sheet && sideSpan(sheet.rows, side, table.r1, table.r2);
  const rows =
    sheet &&
    plainCols &&
    spanThrough(sheet.rows, side, table.r1, table.r2, [plainCols.first, plainCols.last]);
  const cols =
    sheet &&
    plainRows &&
    spanThrough(sheet.cols, side, table.c1, table.c2, [plainRows.first, plainRows.last]);
  if (!sheet || !rows || !cols) return undefined;
  return {
    ...table,
    sheet: sheet.name,
    r1: rows.first,
    r2: rows.last,
    c1: cols.first,
    c2: cols.last,
  };
}

const sameTable = (a: TableRange | undefined, b: TableRange | undefined): boolean =>
  JSON.stringify(a) === JSON.stringify(b);

/**
 * The tables where they are in the merged workbook, merged three ways as the
 * table parts are (unmodelled.ts): each side's table through its own rows and
 * columns, the draft's where Main's is Base's (a table the draft grew or
 * added), Main's otherwise. Undefined when the plan cannot place one.
 */
function tablesThrough(
  sides: Record<SourceSide, readonly TableRange[] | undefined>,
  plan: MergePlan,
): TableRange[] | undefined {
  const byName = (side: SourceSide) =>
    new Map((sides[side] ?? []).map((table) => [table.name.toLowerCase(), table]));
  const base = byName('base');
  const main = byName('main');
  const branch = byName('branch');
  const out: TableRange[] = [];
  for (const key of new Set([...main.keys(), ...branch.keys()])) {
    const at = (side: SourceSide, table: TableRange | undefined) =>
      table && tableThrough(table, side, plan);
    const was = at('base', base.get(key));
    const ours = at('main', main.get(key));
    const theirs = at('branch', branch.get(key));
    if (main.has(key) && !ours) return undefined;
    if (branch.has(key) && !theirs) return undefined;
    // Main's stands unless only the draft changed the table (a table Main removed stays removed)
    const mainUnchanged = base.has(key) ? sameTable(ours, was) : !main.has(key);
    const chosen = mainUnchanged && !(base.has(key) && !main.has(key)) ? theirs : ours;
    if (chosen) out.push(chosen);
  }
  return out;
}

/**
 * The header cell of each column the draft added under a name Main's table
 * has, holding the name Excel gives a second one; and a notice for each.
 */
function headersRenamed(
  renamed: readonly AddedRename[],
  planSheets: readonly PlanSheet[],
  sheets: SheetModel[],
): string[] {
  const notices: string[] = [];
  for (const { table, index, from, to } of renamed) {
    const planSheet = planSheets.find(
      (one) => one.branchName?.toLowerCase() === table.sheet.toLowerCase(),
    );
    const sheet = planSheet && sheets.find((one) => one.name === planSheet.name);
    if (!planSheet || !sheet) continue;
    (planSheet.columnsRenamed ??= []).push({ table: table.name, branchCol: table.c1 + index, to });
    if (table.headerRows !== 0) {
      const r = planSheet.rows.findIndex((origin) => origin.branch === table.r1) + 1;
      const c = planSheet.cols.findIndex((origin) => origin.branch === table.c1 + index) + 1;
      const key = `${r}:${c}`;
      const header = sheet.cells[key];
      if (r > 0 && c > 0)
        sheet.cells[key] = {
          ...header,
          r,
          c,
          value: to,
          text: to,
          runs: undefined,
          formula: undefined,
        };
    }
    notices.push(
      `Both sides added a column named “${from}” to the table “${table.name}” on “${planSheet.name}”: the draft’s is named “${to}” in the merged file, as Excel names a second one.`,
    );
  }
  return notices;
}

export function mergeWorkbooks(
  base: WorkbookModel,
  main: WorkbookModel,
  branch: WorkbookModel,
  resolutions: Resolutions = {},
  opts: MergeOptions = {},
): MergeResult {
  const log = new ConflictLog(resolutions);
  // a side's rows read two ways, the other side editing a disputed one: which was meant is asked
  const { main: mainSide, branch: branchSide } = readingsDecided(
    base,
    { main: sideOf(base, main), branch: sideOf(base, branch) },
    log,
  );
  const [mainContext, branchContext] = [mainSide.context, branchSide.context];
  const pending = new SheetPlanner(base, mainSide, branchSide, log).plan();

  const planSheets: PlanSheet[] = [];
  const stats = { fromMain: 0, fromBranch: 0, both: 0, rowsInserted: 0, rowsDeleted: 0 };
  const changedBy: ChangedCells = { main: [], branch: [] };
  /** what the axis merges did with lines both sides added past the end */
  const axisNotices: string[] = [];

  for (const sheet of pending) {
    if (sheet.kind !== 'three-way') {
      const source =
        sheet.kind === 'main'
          ? main.sheets[must(sheet.mainIndex, 'a sheet from Main has its index')]
          : branch.sheets[must(sheet.branchIndex, 'a sheet from the draft has its index')];
      planSheets.push({
        name: sheet.name,
        kind: sheet.kind,
        mainName: sheet.kind === 'main' ? source.name : undefined,
        branchName: sheet.kind === 'branch' ? source.name : undefined,
        rows: sequentialOrigins(source.rowCount, sheet.kind),
        cols: sequentialOrigins(source.colCount, sheet.kind),
        styleFrom: {},
      });
      continue;
    }
    const baseIndex = must(sheet.baseIndex, 'a three-way sheet has a base index');
    const baseSheet = base.sheets[baseIndex];
    const mainSheet = main.sheets[must(sheet.mainIndex, 'a three-way sheet has a Main index')];
    const branchSheet =
      branch.sheets[must(sheet.branchIndex, 'a three-way sheet has a draft index')];
    const mainAlignment = must(
      mainContext.alignments.get(baseIndex),
      'every sheet Main kept is aligned',
    );
    const branchAlignment = must(
      branchContext.alignments.get(baseIndex),
      'every sheet the draft kept is aligned',
    );
    const sheets = { sheetName: sheet.name, base: baseSheet, main: mainSheet, branch: branchSheet };
    const rows = mergeAxis(
      {
        ...sheets,
        axis: 'row',
        mainPairs: mainAlignment.rows,
        branchPairs: branchAlignment.rows,
        editedByMain: union(
          editedLines(mainSide, baseSheet.name, 'row'),
          noteLines(mainSide, baseSheet, mainSheet, 'row'),
          filledLines(mainSheet, mainAlignment, 'row'),
        ),
        editedByBranch: union(
          editedLines(branchSide, baseSheet.name, 'row'),
          noteLines(branchSide, baseSheet, branchSheet, 'row'),
          filledLines(branchSheet, branchAlignment, 'row'),
        ),
        spansOfMain: spansOf(mainSide, baseSheet, mainSheet, 'row'),
        spansOfBranch: spansOf(branchSide, baseSheet, branchSheet, 'row'),
      },
      log,
    );
    axisNotices.push(...(rows.notices ?? []));
    stats.rowsInserted += rows.inserted;
    stats.rowsDeleted += rows.deleted;
    const cols = mergeAxis(
      {
        ...sheets,
        axis: 'col',
        mainPairs: mainAlignment.cols,
        endAcross: {
          main: lastPaired(mainAlignment.rows),
          branch: lastPaired(branchAlignment.rows),
        },
        branchPairs: branchAlignment.cols,
        editedByMain: union(
          editedLines(mainSide, baseSheet.name, 'col'),
          noteLines(mainSide, baseSheet, mainSheet, 'col'),
          filledLines(mainSheet, mainAlignment, 'col'),
        ),
        editedByBranch: union(
          editedLines(branchSide, baseSheet.name, 'col'),
          noteLines(branchSide, baseSheet, branchSheet, 'col'),
          filledLines(branchSheet, branchAlignment, 'col'),
        ),
        spansOfMain: spansOf(mainSide, baseSheet, mainSheet, 'col'),
        spansOfBranch: spansOf(branchSide, baseSheet, branchSheet, 'col'),
      },
      log,
    );
    axisNotices.push(...(cols.notices ?? []));
    planSheets.push({
      name: sheet.name,
      kind: 'three-way',
      baseName: baseSheet.name,
      mainName: mainSheet.name,
      branchName: branchSheet.name,
      rows: withFormattedTail(
        withAcross(rows.origins, cols.origins, 'row', { main: mainSheet, branch: branchSheet }),
        'row',
        { base: baseSheet, main: mainSheet, branch: branchSheet },
      ),
      cols: withFormattedTail(
        withAcross(cols.origins, rows.origins, 'col', { main: mainSheet, branch: branchSheet }),
        'col',
        { base: baseSheet, main: mainSheet, branch: branchSheet },
      ),
      styleFrom: {},
    });
  }

  // a table or a column one side renamed is named so in the other side's formulas too
  // the columns the plan made one (both sides added the same column at the same place, say)
  const oneColumns = new Set<string>();
  for (const sheet of planSheets)
    if (sheet.mainName !== undefined && sheet.branchName !== undefined)
      for (const origin of sheet.cols)
        if (origin.main !== undefined && origin.branch !== undefined)
          oneColumns.add(
            `${sheet.mainName.toLowerCase()}\u0000${origin.main}\u0000${sheet.branchName.toLowerCase()}\u0000${origin.branch}`,
          );
  const naming = tableNaming(
    { base: base.tables, main: main.tables, branch: branch.tables },
    { main: mainContext.transforms, branch: branchContext.transforms },
    (mainSheet, mainColumn, draftSheet, draftColumn) =>
      oneColumns.has(
        `${mainSheet.toLowerCase()}\u0000${mainColumn}\u0000${draftSheet.toLowerCase()}\u0000${draftColumn}`,
      ),
  );
  const sheets = mergeCells(
    planSheets,
    { base, main, branch },
    log,
    stats,
    changedBy,
    { main: mainContext.transforms, branch: branchContext.transforms },
    naming,
    axisNotices,
  );
  // a column both sides added to a table under one name: the draft's named as Excel names a second
  axisNotices.push(...headersRenamed(naming.addedRenamed, planSheets, sheets));
  // each place's format from the side that changed it, all it says (cell-format.ts)
  const formats = mergeFormats(planSheets, { base, main, branch }, sheets);
  axisNotices.push(...bothFormattedNotices(formats));
  // the merged file is Main's with the draft's changes: its date system, precision and tables
  let model: Workbook = {
    sheets,
    date1904: !!main.date1904,
    precisionAsDisplayed: !!main.precisionAsDisplayed,
    tables: [],
  };
  const plan: MergePlan = {
    sheets: planSheets,
    ...(formats.default ? { formats: { default: formats.default } } : {}),
  };
  // names, notes, rules, visibility and the sheet order; may reorder model and plan together
  const carriedBefore = runReads.carried;
  mergeItems({ base, main, branch }, plan, model, log, naming.removedFor, naming.rewrite);
  if (log.conflicts.length) plan.conflicted = true;
  model.tables = tablesThrough(naming.tables, plan) ?? [];
  // a name, a table, a validation or a format range a side stretched over its added rows (should 3)
  if (runReads.carried > carriedBefore)
    axisNotices.push(
      'A defined name, a table, or a validation or conditional-format range reaching a record added past the end of the data now reaches the last record both sides added.',
    );
  let notice: string | undefined;
  let stale: Pos[] | undefined;
  // only what the merge changed in Main's file is recalculated: Excel's values stand for the rest
  if (opts.recalc !== false)
    ({ model, notice, stale } = recalcModel(model, {
      changed: changedFromMain(model, plan, main),
      calibration: calibrationsFor(plan, { base, main, branch }),
    }));
  const staleNotice = stale ? notRecalculatedNotice(stale) : undefined;
  const notices = [
    coarseMergeNotice(base, mainContext, branchContext),
    ...axisNotices,
    notice,
    staleNotice,
  ].filter((sentence): sentence is string => sentence !== undefined);
  return {
    ...(notices.length ? { notices } : {}),
    model,
    plan,
    conflicts: log.conflicts,
    unresolved: log.unresolved(),
    stats,
    diffMain: mainSide.diff,
    diffBranch: branchSide.diff,
    contexts: { main: mainContext, branch: branchContext },
    changedBy,
  };
}
