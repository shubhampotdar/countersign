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
import { heldAsStored } from './held';
import { sameConstant } from './values';
import type { AlignPair } from '../common/align';
import { ConflictLog, typedText } from '../common/conflicts';
import { must } from '../common/must';
import type { MergeConflict, Resolutions } from '../types';
import { sheetSimilarity, type SheetAlignment } from './align';
import {
  buildDiffContext,
  diffWorkbooks,
  type DiffContext,
  type RowKey,
  type WorkbookDiff,
} from './diff';
import {
  describeCell,
  READING_CHOSEN,
  READING_OTHER,
  rowReadingConflict,
  type ReadingLanding,
  sheetAddAddConflict,
  sheetNameClashConflict,
  sheetDeleteEditConflict,
  sheetRenameConflict,
  type Span,
  cellConflict,
  type CellVersion,
} from './conflicts';
import { colLabel, joinLabels, rowLabel } from './labels';
import { parseRange, toA1 } from './a1';
import { pairedWith, type RowDispute } from './readings';
import { spanRanges } from './spans';
import { mergeAxis } from './merge-axis';
import { mergeCells, type ChangedCells } from './merge-cells';
import { offsetFormula, runReads } from './formula';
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
import { nameClashes } from './name-clashes';
import { decideMoves, laidColumns, sideMoves, type MovePlan, type Moves } from './moves';
import { cellText } from './moved-rows';
import { notRecalculatedNotice, recalcModel } from './recalc';
import {
  cellKey,
  type CellModel,
  cellsOnLine,
  getCell,
  isEmptyCell,
  type Pos,
  type SheetModel,
  type TableRange,
  type Workbook,
  type WorkbookModel,
  listingCells,
} from './types';
import type { AxisMap, SheetTransform } from './formula';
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
   * The versions as the merge read them, where a decided reading of rows
   * rewrote them (readingsDecided): the self-check holds the merged file to these.
   */
  inputs?: { main: WorkbookModel; branch: WorkbookModel };
  /** rows (`baseSheet|row`, lower-cased) a decided reading deleted as its option said: the self-check takes them as decided */
  rowsDeleted?: string[];
  /** rows a side added that moves left out (`side|baseSheet|row`, side row): a record's copy where the record was deleted, or stands elsewhere (moves.ts) */
  rowsDropped?: string[];
  /** rows of the starting point (`baseSheet|row`) a side deleted to move them that the merge kept, its move undone */
  rowsKept?: string[];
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
  /** the columns the person chose to match sheets' rows by (E5), in the starting point's columns */
  rowKeys?: readonly RowKey[];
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
  /** the columns the rows were matched by, kept for the side's diff again after a rewrite */
  rowKeys?: readonly RowKey[];
}

/** A side's diff from the starting point; `givenRows`: sheets whose row pairing was decided. */
function sideOf(
  base: WorkbookModel,
  workbook: WorkbookModel,
  givenRows?: ReadonlyMap<number, AlignPair[]>,
  rowKeys?: readonly RowKey[],
  /** the side's diff before a rewrite: a sheet whose rows are given still reports what they were matched by */
  before?: SideDiff,
): SideDiff {
  // aligning and comparing change no cell: each sheet's cells listed once (types.ts cellList)
  return listingCells(() => {
    const context = buildDiffContext(base, workbook, givenRows, rowKeys);
    if (before)
      for (const [baseIndex, alignment] of context.alignments) {
        const keys = before.context.alignments.get(baseIndex)?.keys;
        if (!alignment.keys && keys) alignment.keys = keys;
      }
    return { workbook, context, diff: diffWorkbooks(base, workbook, context), rowKeys };
  });
}

/**
 * Rows a side moved whole (moved-rows.ts), which the other side edited: each
 * edit goes with its row. The versions are rewritten as for a decided
 * reading (`readingsDecided`): the edited cell laid over the side's moved
 * row and taken back out of the other side's, so the merge reads the move
 * and the edit as one side's, and asks nothing. Without it the edit met a
 * deletion, and the merge asked (or, where the rows also read two ways,
 * asked which reading, though neither kept the edit with its row).
 */
function movesCarried(
  base: WorkbookModel,
  sides: { main: SideDiff; branch: SideDiff },
  carried: ReadonlyMap<number, Record<'main' | 'branch', Moves>>,
  log: ConflictLog,
): { main: SideDiff; branch: SideDiff } {
  const rewrites = { main: new Rewrites(), branch: new Rewrites() };
  for (const side of ['main', 'branch'] as const) {
    const own = sides[side];
    const otherName = side === 'main' ? 'branch' : 'main';
    const other = sides[otherName];
    for (const [baseIndex, alignment] of own.context.alignments) {
      const [ownIndex, otherIndex] = [sideIndex(own, baseIndex), sideIndex(other, baseIndex)];
      if (ownIndex === null || otherIndex === null) continue;
      const baseSheet = base.sheets[baseIndex];
      const moved = carried.get(baseIndex)?.[side];
      if (!moved?.size) continue;
      const columns = partnersOf(alignment.cols);
      const otherSheet = other.workbook.sheets[otherIndex];
      const ownSheet = own.workbook.sheets[ownIndex];
      // a held formula's new stored value (a link the other side refreshed) is an edit that goes
      // with its record, though its formula is the same (the twenty-second review, minor 1: the
      // draft sorted, Main refreshed, and the draft's old values were written under Main's links)
      const changes = (sheetDiffFor(other, baseSheet.name)?.changes ?? []).filter((change) => {
        if (change.type === 'format') return false;
        if (change.type !== 'recalc') return true;
        const theirs = getCell(otherSheet, change.newR, change.newC);
        return !!theirs && heldAsStored(theirs, otherSheet.name);
      });
      for (const change of changes) {
        const row = moved.get(change.oldR)?.row;
        const column = columns.get(change.oldC);
        if (row === undefined || column === null || column === undefined) continue;
        const place = {
          oldR: change.oldR,
          oldC: change.oldC,
          newR: change.newR,
          newC: change.newC,
        };
        // the other side's change leaves its copy of the record either way: the record is the mover's
        rewrites[otherName].revert(otherIndex, place, baseSheet);
        const was = cellText(getCell(baseSheet, change.oldR, change.oldC));
        const mine = getCell(ownSheet, row, column);
        const theirs = getCell(otherSheet, change.newR, change.newC);
        if (change.type === 'recalc' && theirs) {
          // a link the other side refreshed: its value, on the mover's cell as the mover has it,
          // when the mover kept the starting point's value; one the mover refreshed too is the
          // mover's when alike, and asked when not
          const baseValue = getCell(baseSheet, change.oldR, change.oldC)?.value ?? null;
          if (!mine || cellText(mine) !== was) continue;
          if (sameConstant(mine.value, baseValue)) {
            rewrites[side].refresh(ownIndex, mine, theirs.value);
            continue;
          }
          if (sameConstant(mine.value, theirs.value)) continue;
          const choice = movedCellChoice(
            log,
            baseSheet,
            sides.main.workbook.sheets[side === 'main' ? ownIndex : otherIndex].name,
            place,
            {
              [side]: { cell: mine, r: row, c: column },
              [otherName]: { cell: theirs, r: change.newR, c: change.newC },
            } as Record<'main' | 'branch', CellVersion>,
            side,
          );
          if (choice === otherName) rewrites[side].refresh(ownIndex, mine, theirs.value);
          else if (choice === 'base') rewrites[side].refresh(ownIndex, mine, baseValue);
          continue;
        }
        const ownText = cellText(mine);
        if (ownText === was) {
          rewrites[side].lay(ownIndex, row, column, place, otherSheet);
          continue;
        }
        // the mover changed this cell too: the same change agrees; a different one is asked
        if (ownText === cellText(theirs)) continue;
        const versions = {
          [side]: { cell: mine, r: row, c: column },
          [otherName]: { cell: theirs, r: change.newR, c: change.newC },
        } as Record<'main' | 'branch', CellVersion>;
        const choice = movedCellChoice(
          log,
          baseSheet,
          sides.main.workbook.sheets[side === 'main' ? ownIndex : otherIndex].name,
          place,
          versions,
          side,
        );
        if (choice === otherName) rewrites[side].lay(ownIndex, row, column, place, otherSheet);
        else if (choice === 'base')
          rewrites[side].lay(
            ownIndex,
            row,
            column,
            { ...place, newR: change.oldR, newC: change.oldC },
            baseSheet,
          );
      }
    }
  }
  const out = { ...sides };
  for (const side of ['main', 'branch'] as const) {
    const workbook = rewrites[side].applied(sides[side].workbook);
    if (workbook !== sides[side].workbook)
      out[side] = sideOf(
        base,
        workbook,
        withChosen(sides[side], new Map(), workbook),
        sides[side].rowKeys,
        sides[side],
      );
  }
  return out;
}

/**
 * A cell of a moved record both sides changed to different things: asked
 * where the record stands (`at`, a side), with no typed value (the record has
 * no one place for it). Returns 'main', 'branch' or 'base'.
 */
function movedCellChoice(
  log: ConflictLog,
  baseSheet: SheetModel,
  sheetName: string,
  place: { oldR: number; oldC: number },
  versions: Record<'main' | 'branch', CellVersion>,
  at: 'main' | 'branch',
): string {
  const conflict: MergeConflict = {
    ...cellConflict({
      sheetName,
      r: versions[at].r,
      c: versions[at].c,
      baseSheetName: baseSheet.name,
      label: joinLabels(
        rowLabel(baseSheet, place.oldR, place.oldC),
        colLabel(baseSheet, place.oldC, place.oldR),
      ),
      base: { cell: getCell(baseSheet, place.oldR, place.oldC), r: place.oldR, c: place.oldC },
      main: versions.main,
      branch: versions.branch,
    }),
    allowCustom: false,
  };
  return log.decide(conflict, 'main');
}

/**
 * Records moved, as record identity (moves.ts, the sixteenth review, must 1):
 * per sheet, which moved copies the rows' merge leaves out, which deleted rows
 * it keeps, and a side's edits of a record laid on the other side's copy of it.
 * Returns the sides (rewritten where a record's edits were laid), each sheet's
 * plan, and the moves left for `movesCarried`.
 */
function movesDecided(
  base: WorkbookModel,
  sides: { main: SideDiff; branch: SideDiff },
  log: ConflictLog,
): {
  sides: { main: SideDiff; branch: SideDiff };
  plans: Map<number, MovePlan>;
  carried: Map<number, Record<'main' | 'branch', Moves>>;
  /** every record each side moved, by sheet, whatever was decided about the move */
  all: Map<number, Record<'main' | 'branch', Moves>>;
} {
  const plans = new Map<number, MovePlan>();
  const all = new Map<number, Record<'main' | 'branch', Moves>>();
  const carried = new Map<number, Record<'main' | 'branch', Moves>>();
  const rewrites = { main: new Rewrites(), branch: new Rewrites() };
  for (const [baseIndex, mainAlignment] of sides.main.context.alignments) {
    const branchAlignment = sides.branch.context.alignments.get(baseIndex);
    const [mainIndex, branchIndex] = [
      sideIndex(sides.main, baseIndex),
      sideIndex(sides.branch, baseIndex),
    ];
    if (!branchAlignment || mainIndex === null || branchIndex === null) continue;
    const baseSheet = base.sheets[baseIndex];
    const sheets = {
      main: sides.main.workbook.sheets[mainIndex],
      branch: sides.branch.workbook.sheets[branchIndex],
    };
    const rows = { main: mainAlignment.rows, branch: branchAlignment.rows };
    const cols = { main: mainAlignment.cols, branch: branchAlignment.cols };
    const moves = {
      main: sideMoves(baseSheet, sheets.main, rows.main, cols.main, mainAlignment.keys?.movedBy),
      branch: sideMoves(
        baseSheet,
        sheets.branch,
        rows.branch,
        cols.branch,
        branchAlignment.keys?.movedBy,
      ),
    };
    if (!moves.main.size && !moves.branch.size) continue;
    all.set(baseIndex, moves);
    const plan = decideMoves({
      sheetName: sheets.main.name,
      base: baseSheet,
      sheets,
      rows,
      moves,
      log,
    });
    plans.set(baseIndex, plan);
    const indexOf = { main: mainIndex, branch: branchIndex };
    for (const lay of plan.lays)
      for (const { baseCol, fromCol, ontoCol, clash } of laidColumns(
        lay,
        baseSheet,
        sheets,
        cols,
      )) {
        const place = { oldR: lay.baseRow, oldC: baseCol, newR: lay.fromRow, newC: fromCol };
        const choice = clash
          ? movedCellChoice(
              log,
              baseSheet,
              sheets.main.name,
              place,
              {
                [lay.onto]: {
                  cell: getCell(sheets[lay.onto], lay.ontoRow, ontoCol),
                  r: lay.ontoRow,
                  c: ontoCol,
                },
                [lay.from]: {
                  cell: getCell(sheets[lay.from], lay.fromRow, fromCol),
                  r: lay.fromRow,
                  c: fromCol,
                },
              } as Record<'main' | 'branch', CellVersion>,
              lay.onto,
            )
          : lay.from;
        if (choice === lay.from)
          rewrites[lay.onto].lay(indexOf[lay.onto], lay.ontoRow, ontoCol, place, sheets[lay.from]);
        else if (choice === 'base')
          rewrites[lay.onto].lay(
            indexOf[lay.onto],
            lay.ontoRow,
            ontoCol,
            { ...place, newR: lay.baseRow, newC: baseCol },
            baseSheet,
          );
      }
    const left = (side: 'main' | 'branch'): Moves =>
      new Map([...moves[side]].filter(([row]) => !plan.undone[side].has(row)));
    carried.set(baseIndex, { main: left('main'), branch: left('branch') });
  }
  const out = { ...sides };
  for (const side of ['main', 'branch'] as const) {
    const workbook = rewrites[side].applied(sides[side].workbook);
    if (workbook !== sides[side].workbook)
      out[side] = sideOf(
        base,
        workbook,
        withChosen(sides[side], new Map(), workbook),
        sides[side].rowKeys,
        sides[side],
      );
  }
  return { sides: out, plans, carried, all };
}

/**
 * Each record a side moved, with every version's line of it the merged
 * rows left out (its old place, a moved copy the merge did not write) named
 * on the one line of the result that holds it (plan.ts `Origin.records`),
 * so a reference to a cell of the record points there, not at #REF! (the
 * seventeenth review, must 1 and should 2: moves applied to references).
 * A record the result holds on more than one line, or on none, is left.
 */
/** A side's transforms with each record it moved mapped to where the record went. */
function withRecordMoves(
  transforms: Map<string, SheetTransform>,
  base: WorkbookModel,
  moves: Map<number, Record<'main' | 'branch', Moves>>,
  side: 'main' | 'branch',
): Map<string, SheetTransform> {
  const out = new Map(transforms);
  for (const [baseIndex, sheetMoves] of moves) {
    const name = base.sheets[baseIndex]?.name.toLowerCase();
    const transform = name === undefined ? undefined : out.get(name);
    if (!transform || !sheetMoves[side].size) continue;
    const records = new Map([...sheetMoves[side]].map(([row, move]) => [row, move.row]));
    out.set(must(name, 'a moved sheet has a name'), {
      ...transform,
      rows: transform.rows.withRecords(records),
    });
  }
  return out;
}

function withMovedRecords(
  origins: Origin[],
  pairs: Record<'main' | 'branch', readonly AlignPair[]>,
  moves: Record<'main' | 'branch', Moves> | undefined,
): Origin[] {
  if (!moves) return origins;
  const lineOf = {
    base: new Map<number, number>(),
    main: new Map<number, number>(),
    branch: new Map<number, number>(),
  };
  origins.forEach((origin, i) => {
    for (const side of ['base', 'main', 'branch'] as const) {
      const at = origin[side];
      if (at !== undefined) lineOf[side].set(at, i);
    }
  });
  const partner = (side: 'main' | 'branch') => {
    const out = new Map<number, number>();
    for (const pair of pairs[side])
      if (pair.a !== null && pair.b !== null) out.set(pair.a + 1, pair.b + 1);
    return out;
  };
  const partners = { main: partner('main'), branch: partner('branch') };
  const out = [...origins];
  for (const record of new Set([...moves.main.keys(), ...moves.branch.keys()])) {
    const rows: Record<SourceSide, number | undefined> = {
      base: record,
      main: moves.main.get(record)?.row ?? partners.main.get(record),
      branch: moves.branch.get(record)?.row ?? partners.branch.get(record),
    };
    const lines = new Set<number>();
    for (const side of ['base', 'main', 'branch'] as const) {
      const row = rows[side];
      const line = row === undefined ? undefined : lineOf[side].get(row);
      if (line !== undefined) lines.add(line);
    }
    if (lines.size !== 1) continue;
    const [line] = lines;
    for (const side of ['base', 'main', 'branch'] as const) {
      const row = rows[side];
      if (row === undefined || lineOf[side].has(row)) continue;
      const origin = out[line];
      out[line] = {
        ...origin,
        records: { ...origin.records, [side]: [...(origin.records?.[side] ?? []), row] },
      };
    }
  }
  return out;
}

/**
 * Each side's rows that read two ways about equally (readings.ts) where the
 * other side changed a disputed row (a cell typed, the row deleted, a row
 * inserted beside it): a conflict naming both readings, one per disputed
 * block, decided by its own id (the fifteenth review, must 1).
 *
 * Whichever is decided, the option writes what it lists (the fifteenth
 * review, the guard): the side's rows, with the other side's typed cells
 * laid over them where that reading lands each, and nothing more is asked.
 * That is done by rewriting the two versions the merge then reads, before
 * anything else: each such cell is put into the side's row it lands on, and
 * taken back out of the other side's (where it would otherwise land by the
 * chosen pairing, and be asked about again). A row the other side deleted or
 * inserted goes by the reading's pairing, which the side is compared with
 * again where the other reading was decided. The self-check reads the same
 * rewritten versions (`inputs`), so it holds the merge to what the options
 * said; the writers read the versions as they came.
 */
function readingsDecided(
  base: WorkbookModel,
  sides: { main: SideDiff; branch: SideDiff },
  log: ConflictLog,
  /** every record each side moved, by sheet: a reading that takes a moved record for another row is no reading */
  movedRecords: ReadonlyMap<number, Record<'main' | 'branch', Moves>> = new Map(),
): { main: SideDiff; branch: SideDiff; deleted: Map<number, Set<number>> } {
  const rewrites = { main: new Rewrites(), branch: new Rewrites() };
  /** per base sheet, the rows the other side deleted inside a decided block: the option said what each takes */
  const deleted = new Map<number, Set<number>>();
  const given = { main: new Map<number, Segment[]>(), branch: new Map<number, Segment[]>() };
  for (const side of ['main', 'branch'] as const) {
    const own = sides[side];
    const otherName = side === 'main' ? 'branch' : 'main';
    const other = sides[otherName];
    for (const [baseIndex, alignment] of own.context.alignments) {
      const otherIndex = sideIndex(other, baseIndex);
      const ownIndex = sideIndex(own, baseIndex);
      if (!alignment.disputes || otherIndex === null || ownIndex === null) continue;
      const baseSheet = base.sheets[baseIndex];
      const otherAlignment = other.context.alignments.get(baseIndex);
      const touched = touchedRows(other, baseSheet.name, otherAlignment);
      for (const dispute of alignment.disputes) {
        const hit = dispute.rows.filter((row) => touched.all.has(row));
        if (!hit.length) continue;
        const [first, last] = dispute.span;
        const spanRows = Array.from({ length: last - first + 1 }, (_, i) => first + i);
        const rows = readingRows(alignment.rows, dispute);
        if (
          readsMoveAsEdit(rows[READING_OTHER[dispute.reading]], movedRecords.get(baseIndex)?.[side])
        )
          continue;
        const landings = landingsOf(other, baseSheet.name, spanRows, alignment.cols, rows, hit);
        const gone = spanRows.filter((row) => touched.deleted.has(row));
        if (gone.length)
          deleted.set(baseIndex, union(deleted.get(baseIndex) ?? new Set(), new Set(gone)));
        const ownSheet = own.workbook.sheets[ownIndex];
        const mainIndex = side === 'main' ? ownIndex : otherIndex;
        const conflict = rowReadingConflict({
          sheetName: sides.main.workbook.sheets[mainIndex].name,
          base: baseSheet,
          side,
          sideSheet: ownSheet,
          otherSheet: other.workbook.sheets[otherIndex],
          dispute,
          edited: hit,
          landings,
          sideRows: sideRowsOf(alignment.rows, dispute),
          otherRows: otherRowsOf(otherAlignment?.rows ?? [], spanRows),
          removed: {
            follow: gone.flatMap((row) => rows.follow.get(row) ?? []),
            stay: gone.flatMap((row) => rows.stay.get(row) ?? []),
          },
          deleted: gone,
        });
        const key = log.decide(conflict, READING_CHOSEN[dispute.reading]) as 'follow' | 'stay';
        // the other side's typed cells: into the side's row they land on, out of the other side's
        for (const landing of landings) {
          if (!landing.place) continue;
          const row = landing[key];
          rewrites[otherName].revert(otherIndex, landing.place, baseSheet);
          if (row !== null)
            rewrites[side].lay(
              ownIndex,
              row,
              landing.column,
              landing.place,
              other.workbook.sheets[otherIndex],
            );
        }
        // a row the other side deleted or inserted goes by the reading decided
        const structural = spanRows.some(
          (row) => touched.deleted.has(row) || touched.beside.has(row),
        );
        if (structural && key === READING_OTHER[dispute.reading]) {
          // names moved round: the record the other side deleted (else one it changed) keeps the
          // row its name moved to, so its deletion takes that row
          const keep = gone.find((row) => dispute.rows.includes(row)) ?? hit[0];
          const target = rows.follow.get(keep);
          const alternative =
            dispute.reading === 'shift'
              ? dispute.other
              : target === null || target === undefined
                ? alignment.rows
                : pairedWith(alignment.rows, keep - 1, target - 1);
          const segments = given[side].get(baseIndex) ?? [];
          segments.push(segmentOf(alignment.rows, alternative));
          given[side].set(baseIndex, segments);
        }
      }
    }
  }
  const out = { ...sides, deleted };
  for (const side of ['main', 'branch'] as const) {
    const workbook = rewrites[side].applied(sides[side].workbook);
    const pairings = new Map<number, AlignPair[]>();
    for (const [baseIndex, segments] of given[side]) {
      const alignment = must(
        sides[side].context.alignments.get(baseIndex),
        'a disputed sheet is aligned',
      );
      pairings.set(baseIndex, spliced(alignment.rows, segments));
    }
    if (workbook !== sides[side].workbook || pairings.size)
      out[side] = sideOf(
        base,
        workbook,
        withChosen(sides[side], pairings, workbook),
        sides[side].rowKeys,
        sides[side],
      );
  }
  return out;
}

/**
 * The row pairing each sheet of a rewritten side is compared with: the one
 * decided where a reading was, and the one chosen before elsewhere (the
 * rewrite changed only cells the readings landed, which must not move rows).
 */
function withChosen(
  side: SideDiff,
  decided: ReadonlyMap<number, AlignPair[]>,
  workbook: WorkbookModel,
): Map<number, AlignPair[]> {
  const out = new Map(decided);
  if (workbook === side.workbook) return out;
  for (const [baseIndex, alignment] of side.context.alignments)
    if (!out.has(baseIndex)) out.set(baseIndex, alignment.rows);
  return out;
}

/** A stretch of the chosen pairing (indices `from`–`to`) and what replaces it under another reading. */
interface Segment {
  from: number;
  to: number;
  pairs: AlignPair[];
}

const samePair = (x: AlignPair | undefined, y: AlignPair | undefined) =>
  !!x && !!y && x.a === y.a && x.b === y.b;

/** Where another reading's whole pairing differs from the chosen one: one stretch. */
function segmentOf(chosen: AlignPair[], other: AlignPair[]): Segment {
  let from = 0;
  while (from < chosen.length && samePair(chosen[from], other[from])) from++;
  let tail = 0;
  while (
    tail < chosen.length - from &&
    tail < other.length - from &&
    samePair(chosen[chosen.length - 1 - tail], other[other.length - 1 - tail])
  )
    tail++;
  return { from, to: chosen.length - 1 - tail, pairs: other.slice(from, other.length - tail) };
}

/** The chosen pairing with each decided block's stretch replaced; a block overlapping an earlier one keeps the chosen. */
function spliced(chosen: AlignPair[], segments: Segment[]): AlignPair[] {
  const out: AlignPair[] = [];
  let at = 0;
  for (const segment of segments.toSorted((x, y) => x.from - y.from)) {
    if (segment.from < at) continue;
    // one at a time: a spread of a whole sheet's rows overflows the stack
    for (let i = at; i < segment.from; i++) out.push(chosen[i]);
    for (const pair of segment.pairs) out.push(pair);
    at = segment.to + 1;
  }
  for (let i = at; i < chosen.length; i++) out.push(chosen[i]);
  return out;
}

/** The other side's rows (1-based) holding the given rows of the starting point, with any it added between them. */
function otherRowsOf(pairs: AlignPair[], rows: number[]): number[] {
  const position = positionsOf(pairs);
  const range = new Range();
  for (const row of rows) range.add(position[row] ?? 0);
  return range.rows();
}

/** The side's rows (1-based) a dispute's block covers under either reading, first to last. */
function sideRowsOf(chosen: AlignPair[], dispute: RowDispute): number[] {
  const [first, last] = dispute.span;
  const range = new Range();
  for (const row of dispute.added) range.add(row);
  for (const position of [positionsOf(chosen), positionsOf(dispute.other)])
    for (let row = first; row <= last; row++) range.add(position[row] ?? 0);
  return range.rows();
}

/**
 * Each row of the starting point (1-based) to its partner's row in `pairs`, 0
 * where it has none. Kept per pairing: a sheet's disputes each read the whole
 * pairing, and building it for each, or each row, grew with the square of the
 * rows (the sixteenth review, must 2).
 */
const pairingPositions = new WeakMap<readonly AlignPair[], Int32Array>();
function positionsOf(pairs: readonly AlignPair[]): Int32Array {
  const known = pairingPositions.get(pairs);
  if (known) return known;
  let most = 0;
  for (const pair of pairs) if (pair.a !== null && pair.a + 1 > most) most = pair.a + 1;
  const out = new Int32Array(most + 1);
  for (const pair of pairs) if (pair.a !== null && pair.b !== null) out[pair.a + 1] = pair.b + 1;
  pairingPositions.set(pairs, out);
  return out;
}

/** The first and last of some rows (1-based; 0 is none), as every row between: no spread over a long list. */
class Range {
  private low = Infinity;
  private high = -Infinity;
  add(row: number): void {
    if (row <= 0) return;
    if (row < this.low) this.low = row;
    if (row > this.high) this.high = row;
  }
  rows(): number[] {
    if (this.high < this.low) return [];
    return Array.from({ length: this.high - this.low + 1 }, (_, i) => this.low + i);
  }
}

/**
 * The starting point's rows (1-based) the other side changed: a cell typed
 * in it (`edited`), the row deleted, or a row inserted next to it (`beside`).
 */
function touchedRows(
  other: SideDiff,
  baseName: string,
  alignment: SheetAlignment | undefined,
): { all: Set<number>; deleted: Set<number>; beside: Set<number> } {
  const edited = editedLines(other, baseName, 'row');
  const deleted = new Set<number>();
  const beside = new Set<number>();
  const pairs = alignment?.rows ?? [];
  for (let i = 0; i < pairs.length; i++) {
    const { a, b } = pairs[i];
    if (a !== null && b === null) deleted.add(a + 1);
    if (a !== null || b === null) continue;
    // an inserted row: the old rows on either side of it
    for (const step of [-1, 1]) {
      let j = i + step;
      while (j >= 0 && j < pairs.length && pairs[j].a === null) j += step;
      const near = pairs[j]?.a;
      if (near !== undefined && near !== null) beside.add(near + 1);
    }
  }
  return { all: union(edited, deleted, beside), deleted, beside };
}

/** A cell's place at the starting point and on the other side, 1-based. */
interface Place {
  oldR: number;
  oldC: number;
  newR: number;
  newC: number;
}

/** A cell's content (formula, value, rich text, display text) moved to another place, its formula with it. */
function movedContent(
  cell: CellModel | undefined,
  r: number,
  c: number,
): Pick<CellModel, 'formula' | 'value' | 'runs' | 'text' | 'array' | 'spill'> | undefined {
  if (!cell || isEmptyCell(cell)) return undefined;
  const { formula, value, runs, text, array, spill } = cell;
  return {
    ...(formula === undefined ? {} : { formula: offsetFormula(formula, r - cell.r, c - cell.c) }),
    value,
    ...(runs ? { runs } : {}),
    ...(text === undefined ? {} : { text }),
    ...(array ? { array } : {}),
    ...(spill ? { spill } : {}),
  };
}

/** Cells to put into a version's sheets before the merge reads it: content only, each cell's format kept. */
class Rewrites {
  private readonly sheets = new Map<
    number,
    Map<string, { r: number; c: number; from?: CellModel }>
  >();

  private set(sheet: number, r: number, c: number, from: CellModel | undefined): void {
    if (!this.sheets.has(sheet)) this.sheets.set(sheet, new Map());
    this.sheets.get(sheet)?.set(`${r}:${c}`, { r, c, from });
  }

  /** The other side's typed cell put back as the starting point had it. */
  revert(sheet: number, place: Place, baseSheet: SheetModel): void {
    this.set(sheet, place.newR, place.newC, getCell(baseSheet, place.oldR, place.oldC));
  }

  /**
   * The other side's new stored value of a held formula (a link it refreshed)
   * laid on the side's own cell, its formula as the side has it: Excel keeps a
   * moved link's text, so only the value goes with the record.
   */
  refresh(sheet: number, own: CellModel, value: CellModel['value']): void {
    this.set(sheet, own.r, own.c, { ...own, value });
  }

  /** The other side's typed cell laid over the side's row it lands on. */
  lay(sheet: number, row: number, column: number, place: Place, otherSheet: SheetModel): void {
    this.set(sheet, row, column, getCell(otherSheet, place.newR, place.newC));
  }

  /** The workbook with these cells written, itself when there are none. */
  applied(workbook: WorkbookModel): WorkbookModel {
    if (!this.sheets.size) return workbook;
    const sheets = workbook.sheets.map((sheet, index) => {
      const cells = this.sheets.get(index);
      if (!cells) return sheet;
      const out: Record<string, CellModel> = { ...sheet.cells };
      let { rowCount, colCount } = sheet;
      for (const [key, { r, c, from }] of cells) {
        const was = out[key];
        const content = movedContent(from, r, c);
        const format = was
          ? { numFmt: was.numFmt, styleKey: was.styleKey }
          : { numFmt: from?.numFmt, styleKey: from?.styleKey };
        if (!content && !format.styleKey) delete out[key];
        else {
          out[key] = {
            r,
            c,
            value: null,
            ...content,
            ...(format.numFmt === undefined ? {} : { numFmt: format.numFmt }),
            ...(format.styleKey === undefined ? {} : { styleKey: format.styleKey }),
          };
          rowCount = Math.max(rowCount, r);
          colCount = Math.max(colCount, c);
        }
      }
      return { ...sheet, cells: out, rowCount, colCount };
    });
    return { ...workbook, sheets };
  }
}

/** Each old line (1-based) to its new line, or null where it was deleted. */
function partnersOf(pairs: AlignPair[]): Map<number, number | null> {
  const out = new Map<number, number | null>();
  for (const pair of pairs)
    if (pair.a !== null) out.set(pair.a + 1, pair.b === null ? null : pair.b + 1);
  return out;
}

/**
 * Whether a reading pairs a row of the starting point with the side's row
 * that is another record moved there unedited (moves.ts): that reading would write
 * the moved record twice, once as moved and once as an edit of the row,
 * and lose the row's own record (the seventeenth review, p04), so it is not
 * offered.
 */
function readsMoveAsEdit(
  reading: ReadonlyMap<number, number | null>,
  moves: Moves | undefined,
): boolean {
  if (!moves?.size) return false;
  // a record moved unedited: one moved with an edit may be a row deleted and another added
  const copies = new Map(
    [...moves].filter(([, move]) => !move.edited).map(([from, move]) => [move.row, from]),
  );
  for (const [from, to] of reading) {
    if (to === null) continue;
    const record = copies.get(to);
    if (record !== undefined && record !== from) return true;
  }
  return false;
}

/** Each starting point's row (1-based) to the side's row its record goes to ('follow') or that stays in its place ('stay'). */
interface ReadingRows {
  follow: Map<number, number | null>;
  stay: Map<number, number | null>;
}

function readingRows(chosen: AlignPair[], dispute: RowDispute): ReadingRows {
  const [inChosen, inOther] = [partnersOf(chosen), partnersOf(dispute.other)];
  if (dispute.reading === 'shift') return { follow: inChosen, stay: inOther };
  // swapped names (or names moved round): each record now stands where its name went
  const moved = new Map(inChosen);
  for (const [from, to] of dispute.moves ?? []) moved.set(from, inChosen.get(to) ?? null);
  return { follow: moved, stay: inChosen };
}

/**
 * Where each of the other side's typed cells in the block lands under each
 * reading: the cell at the starting point and what the other side put in it,
 * and the row (1-based, on the side read two ways) it goes to with its record
 * ('follow') or stays on ('stay').
 */
function landingsOf(
  other: SideDiff,
  baseName: string,
  rows: number[],
  cols: AlignPair[],
  { follow, stay }: ReadingRows,
  hit: number[],
): ReadingLanding[] {
  const columns = partnersOf(cols);
  const sheetDiff = sheetDiffFor(other, baseName);
  const sheet =
    sheetDiff?.newIndex === undefined ? null : other.workbook.sheets[sheetDiff.newIndex];
  const wanted = new Set(rows);
  const disputed = new Set(hit);
  const out: ReadingLanding[] = [];
  for (const change of sheetDiff?.changes ?? []) {
    if (change.type === 'recalc' || change.type === 'format' || !wanted.has(change.oldR)) continue;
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
      fromColumn: change.newC,
      disputed: disputed.has(change.oldR),
      place: { oldR: change.oldR, oldC: change.oldC, newR: change.newR, newC: change.newC },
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
    this.namesClashing();
    for (const pair of this.branch.context.match.pairs)
      if (pair.a === null) this.planBranchAddition(pair.b);
    this.pending.sort((x, y) => x.order - y.order);
    return this.pending;
  }

  /** Who gave a planned sheet its name, and the name it has otherwise (for a sheet of the starting point). */
  private namedBy(planned: PendingSheet): { by: Side; other?: string; was?: string } | undefined {
    if (planned.kind === 'main') return { by: 'main' };
    if (planned.kind === 'branch') return { by: 'branch' };
    if (planned.kind !== 'three-way' || planned.baseIndex === undefined) return undefined;
    const was = this.base.sheets[planned.baseIndex].name;
    const mainName = this.main.workbook.sheets[must(planned.mainIndex, 'three-way')].name;
    const branchName = this.branch.workbook.sheets[must(planned.branchIndex, 'three-way')].name;
    if (planned.name === mainName && mainName !== was)
      return { by: 'main', other: branchName, was };
    if (planned.name === branchName && branchName !== was)
      return { by: 'branch', other: mainName, was };
    return undefined;
  }

  /** A name free in the plan: the name itself, or "Name (2)", "Name (3)"… */
  private freeName(name: string): string {
    const taken = new Set(this.pending.map((planned) => planned.name.toLowerCase()));
    for (let n = 2; ; n++) if (!taken.has(`${name} (${n})`.toLowerCase())) return `${name} (${n})`;
  }

  /**
   * Two planned sheets of one name, one named so by Main and one by the draft
   * (renamed, or added by Main): asked which keeps it. The other keeps the
   * name its other side gives it, or "Name (2)" for an added sheet.
   */
  private namesClashing(): void {
    const byName = new Map<string, PendingSheet[]>();
    for (const planned of this.pending) {
      const key = planned.name.toLowerCase();
      const group = byName.get(key);
      if (group) group.push(planned);
      else byName.set(key, [planned]);
    }
    for (const group of byName.values()) {
      if (group.length !== 2) continue;
      const named = group.map((planned) => ({ planned, how: this.namedBy(planned) }));
      const mainSheet = named.find((one) => one.how?.by === 'main');
      const draftSheet = named.find((one) => one.how?.by === 'branch');
      if (!mainSheet?.how || !draftSheet?.how) continue;
      this.askName(mainSheet.planned, mainSheet.how, draftSheet.planned, draftSheet.how);
    }
  }

  private askName(
    mainSheet: PendingSheet,
    mainHow: { other?: string; was?: string },
    draftSheet: PendingSheet,
    draftHow: { other?: string; was?: string },
  ): void {
    const name = mainSheet.name;
    const otherName = (planned: PendingSheet, how: { other?: string }) =>
      how.other ?? this.freeName(planned.name);
    const [mainElse, draftElse] = [otherName(mainSheet, mainHow), otherName(draftSheet, draftHow)];
    const what = (side: string, planned: PendingSheet, how: { was?: string }) =>
      how.was === undefined
        ? `${side} added the sheet “${planned.name}”`
        : `${side} renamed “${how.was}” to “${planned.name}”`;
    const conflict = sheetNameClashConflict({
      name,
      main: what('Main', mainSheet, mainHow),
      branch: what('This draft', draftSheet, draftHow),
      mainKeeps: `“${mainSheet.name}” is Main’s sheet; the draft’s is “${draftElse}”`,
      branchKeeps: `“${draftSheet.name}” is the draft’s sheet; Main’s is “${mainElse}”`,
    });
    if (this.log.decide(conflict, 'main') === 'branch') mainSheet.name = mainElse;
    else draftSheet.name = draftElse;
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
      // a sheet of the starting point Main renamed to this name: two sheets, one name
      const how = this.namedBy(clash);
      if (clash.kind === 'three-way' && how?.by === 'main') {
        const added: PendingSheet = {
          name: sheet.name,
          kind: 'branch',
          branchIndex,
          order: clash.order + BETWEEN,
        };
        this.askName(clash, how, added, {});
        this.pending.push(added);
        return;
      }
      if (clash.kind === 'main') {
        const mainIndex = must(clash.mainIndex, 'a sheet planned from Main has its index');
        // the same sheet added on both sides
        if (sheetSimilarity(this.main.workbook.sheets[mainIndex], sheet) === 1) return;
      }
      const otherName = this.freeName(sheet.name);
      const choice = this.log.decide(sheetAddAddConflict(sheet.name, otherName), 'main');
      if (choice === 'both') {
        this.pending.push({
          name: otherName,
          kind: 'branch',
          branchIndex,
          order: clash.order + BETWEEN,
        });
        return;
      }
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
  const extent = (index: number, count: number): number => {
    let most = count;
    for (const at of positions) if (at[index] > most) most = at[index];
    return most;
  };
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

/** A set without the members of another, itself when there are none to take out. */
function without(set: Set<number>, gone: ReadonlySet<number> | undefined): Set<number> {
  if (!gone?.size) return set;
  return new Set([...set].filter((member) => !gone.has(member)));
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
  extents: Record<'base' | Side, { row: number; col: number }>,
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
  const more = Math.max(...sides.map((side) => extents[side][axis] + shift[side] - origins.length));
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

/** Each side's moved copies: its line -> the record's line of the starting point. */
function copiesOf(
  moves: Record<'main' | 'branch', Moves> | undefined,
): Record<'main' | 'branch', Map<number, number>> {
  const of = (side: 'main' | 'branch') =>
    new Map([...(moves?.[side] ?? [])].map(([record, move]) => [move.row, record] as const));
  return { main: of('main'), branch: of('branch') };
}

/** The rows moves left out and kept, keyed for the self-check (`side|baseSheet|row`, `baseSheet|row`). */
function movedRowsOf(
  base: WorkbookModel,
  plans: ReadonlyMap<number, MovePlan>,
  leftOut: readonly string[],
  restored: readonly string[],
): { rowsDropped?: string[]; rowsKept?: string[] } {
  const rowsDropped: string[] = [...leftOut];
  const rowsKept: string[] = [...restored];
  for (const [baseIndex, plan] of plans) {
    const sheet = base.sheets[baseIndex].name.toLowerCase();
    for (const side of ['main', 'branch'] as const) {
      for (const row of plan.dropped[side]) rowsDropped.push(`${side}|${sheet}|${row}`);
      for (const row of plan.kept[side]) rowsKept.push(`${sheet}|${row}`);
    }
  }
  return {
    ...(rowsDropped.length ? { rowsDropped } : {}),
    ...(rowsKept.length ? { rowsKept } : {}),
  };
}

export function mergeWorkbooks(
  base: WorkbookModel,
  mainIn: WorkbookModel,
  branchIn: WorkbookModel,
  resolutions: Resolutions = {},
  opts: MergeOptions = {},
): MergeResult {
  const log = new ConflictLog(resolutions);
  // two names the sides gave that Excel needs apart: which stands is asked, the other undone
  const clashes = nameClashes(base, mainIn, branchIn, log);
  // a side's rows read two ways, the other side changing a disputed one: which was meant is asked,
  // and the versions are rewritten so the merge writes what the decided option lists
  // records moved: deleted on one side and moved on the other, or moved by both, are one record
  const moved = movesDecided(
    base,
    // one listing of the starting point's cells for both sides
    listingCells(() => ({
      main: sideOf(base, clashes.main, undefined, opts.rowKeys),
      branch: sideOf(base, clashes.branch, undefined, opts.rowKeys),
    })),
    log,
  );
  const {
    main: mainSide,
    branch: branchSide,
    deleted: deletedInReadings,
  } = readingsDecided(base, movesCarried(base, moved.sides, moved.carried, log), log, moved.all);
  const [main, branch] = [mainSide.workbook, branchSide.workbook];
  const [mainContext, branchContext] = [mainSide.context, branchSide.context];
  const pending = new SheetPlanner(base, mainSide, branchSide, log).plan();

  const planSheets: PlanSheet[] = [];
  const stats = { fromMain: 0, fromBranch: 0, both: 0, rowsInserted: 0, rowsDeleted: 0 };
  const changedBy: ChangedCells = { main: [], branch: [] };
  /** what the axis merges did with lines both sides added past the end */
  const axisNotices: string[] = [];
  const copiesLeftOut: string[] = [];
  const recordsRestored: string[] = [];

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
        // a row deleted inside a decided reading's block goes as that option said, unasked
        editedByMain: without(
          union(
            editedLines(mainSide, baseSheet.name, 'row'),
            noteLines(mainSide, baseSheet, mainSheet, 'row'),
            filledLines(mainSheet, mainAlignment, 'row'),
          ),
          deletedInReadings.get(baseIndex),
        ),
        editedByBranch: without(
          union(
            editedLines(branchSide, baseSheet.name, 'row'),
            noteLines(branchSide, baseSheet, branchSheet, 'row'),
            filledLines(branchSheet, branchAlignment, 'row'),
          ),
          deletedInReadings.get(baseIndex),
        ),
        spansOfMain: spansOf(mainSide, baseSheet, mainSheet, 'row'),
        spansOfBranch: spansOf(branchSide, baseSheet, branchSheet, 'row'),
        ...(moved.plans.has(baseIndex)
          ? { dropped: moved.plans.get(baseIndex)?.dropped, kept: moved.plans.get(baseIndex)?.kept }
          : {}),
        ...(moved.carried.has(baseIndex) ? { copies: copiesOf(moved.carried.get(baseIndex)) } : {}),
      },
      log,
    );
    axisNotices.push(...(rows.notices ?? []));
    for (const { side, line } of rows.copiesLeftOut ?? [])
      copiesLeftOut.push(`${side}|${baseSheet.name.toLowerCase()}|${line}`);
    for (const line of rows.recordsRestored ?? [])
      recordsRestored.push(`${baseSheet.name.toLowerCase()}|${line}`);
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
    const extents = {
      base: formattedExtent(baseSheet),
      main: formattedExtent(mainSheet),
      branch: formattedExtent(branchSheet),
    };
    planSheets.push({
      name: sheet.name,
      kind: 'three-way',
      baseName: baseSheet.name,
      mainName: mainSheet.name,
      branchName: branchSheet.name,
      rows: withFormattedTail(
        withMovedRecords(
          withAcross(rows.origins, cols.origins, 'row', { main: mainSheet, branch: branchSheet }),
          { main: mainAlignment.rows, branch: branchAlignment.rows },
          moved.all.get(baseIndex),
        ),
        'row',
        { base: baseSheet, main: mainSheet, branch: branchSheet },
        extents,
      ),
      cols: withFormattedTail(
        withAcross(cols.origins, rows.origins, 'col', { main: mainSheet, branch: branchSheet }),
        'col',
        { base: baseSheet, main: mainSheet, branch: branchSheet },
        extents,
      ),
      styleFrom: {},
      lengths: {
        rows: { base: baseSheet.rowCount, main: mainSheet.rowCount, branch: branchSheet.rowCount },
        cols: { base: baseSheet.colCount, main: mainSheet.colCount, branch: branchSheet.colCount },
      },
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
  // the starting point's rows to each side's, a moved record's row to where the record went (moves.ts):
  // a range follows its records through a sort, not its two ends (the eighteenth review, should 4)
  const fromBase = {
    main: withRecordMoves(mainContext.transforms, base, moved.all, 'main'),
    branch: withRecordMoves(branchContext.transforms, base, moved.all, 'branch'),
  };
  const sheets = mergeCells(
    planSheets,
    { base, main, branch },
    log,
    stats,
    changedBy,
    fromBase,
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
    ...(clashes.kept.length ? { namesKept: clashes.kept } : {}),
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
      // against Main as it came in: an edit laid here on Main's moved record (movesCarried) is a
      // change to its file, which Main's rewritten copy hides (the real-file run, report 2, F9)
      changed: changedFromMain(model, plan, clashes.main),
      // each side's stored values against its own inputs as it came in: a side rewritten here (an
      // edit laid on a moved record, merge.ts movesCarried) holds new inputs beside the values Excel
      // stored for the old ones (the sixteenth review, minor 1)
      calibration: calibrationsFor(plan, { base, main: clashes.main, branch: clashes.branch }),
      // a link a side refreshed comes with that side's stored value: what it feeds is computed
      heldTaken: changedBy.held ?? [],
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
    ...(main !== mainIn || branch !== branchIn ? { inputs: { main, branch } } : {}),
    ...movedRowsOf(base, moved.plans, copiesLeftOut, recordsRestored),
    ...(deletedInReadings.size
      ? {
          rowsDeleted: [...deletedInReadings].flatMap(([baseIndex, rows]) =>
            [...rows].map((row) => `${base.sheets[baseIndex].name.toLowerCase()}|${row}`),
          ),
        }
      : {}),
  };
}
