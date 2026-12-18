/**
 * Two-way semantic diff of workbooks.
 *
 * - Sheets are matched by name, then by content similarity (renames), and
 *   their rows and columns are aligned (align.ts) so an inserted row does not
 *   make every cell below it look changed.
 * - Formulas are compared after rewriting the old formula for the structural
 *   change (exactly what Excel does when you insert a row), so references that
 *   merely shifted are not reported.
 * - Each changed cell is classified (classify.ts): input value, formula,
 *   recalculated value only (downstream effect), or formatting only; adjacent
 *   cells that changed the same way are grouped into runs (runs.ts).
 * - The work follows the cells, never the positions: a sheet reaching
 *   XFD1048576 holds 17 billion positions, nearly all empty. Aligning rows
 *   and columns draws on one work budget per comparison; past it some are
 *   paired by position, and the diff says so in `notices`.
 * - The counts and the summary are derived from what the diff lists, never
 *   counted apart from it; what the model holds and no list has an item for
 *   is named in `alsoDifferent`, so a diff is "No changes" only for two
 *   workbooks equal in everything the model holds (review 9, item 12).
 */
import { formatsDiffer } from './cell-format';
import { AlignBudget, type AlignPair } from '../common/align';
import { must } from '../common/must';
import { plural } from '../common/text';
import type { WorkbookItemChanges } from '../items';
import { quoteSheetName, toA1 } from './a1';
import { notRecalculatedNotice, staleCells } from './recalc';
import { alsoDifferent } from './also-different';
import { DEFAULT_LIMITS } from '../common/limits';
import { residueDifferences } from './residue';
import { sideMoves } from './moves';
import type { KeyNotUsedReason } from './key-reasons';
import { cellText } from './moved-rows';

/** Each listing phrase of a diff's `alsoDifferent` with every place it lists (it shows three). */
const placesSaid = new WeakMap<WorkbookDiff, Map<string, string[]>>();

/** The whole list of columns, rows or cells a phrase of `diff.alsoDifferent` names the first three of. */
export function placesListed(diff: WorkbookDiff, phrase: string): string[] | undefined {
  return placesSaid.get(diff)?.get(phrase);
}
import { diffItems, summarizeItems } from './items-diff';
import {
  alignSheets,
  axisMapFrom,
  matchSheets,
  pastTheEnd,
  type EndedPairs,
  type KeyColumnFound,
  type SheetAlignment,
  type WorkbookMatch,
} from './align';
import { CHANGE_TYPE_ORDER, classify, snapshot, volatileIn, type CellChange } from './classify';
import { AxisMap, type SheetTransform } from './formula';
import { cellLabel, colLabel, rowLabel } from './labels';
import { groupRuns, type ChangeRun } from './runs';
import {
  getCell,
  lineHolds,
  type CellModel,
  type SheetModel,
  type WorkbookModel,
  cellList,
} from './types';
import { sameComputed } from './values';

export interface AxisEntry {
  old: number | null;
  new: number | null;
  status: 'same' | 'inserted' | 'deleted';
  /** an inserted line past the end of the earlier version's data: added at the end (StructuralChange.atEnd) */
  atEnd?: true;
}

export interface StructuralChange {
  kind: 'row-inserted' | 'row-deleted' | 'col-inserted' | 'col-deleted';
  /** Row/column number in the new sheet (inserted) or old sheet (deleted). */
  index: number;
  label?: string;
  /**
   * A line inserted past the end of the earlier version's data, holding
   * something: added at the end, not inserted between others, and counted in
   * rowsAdded or colsAdded rather than rowsInserted or colsInserted (the tenth
   * review, must 5). Empty lines past the end are not lines (align.ts pastTheEnd).
   */
  atEnd?: true;
}

export interface DiffCounts {
  input: number;
  formula: number;
  recalc: number;
  format: number;
  /** formulas replaced by typed numbers (a subset of `formula`) */
  hardcoded: number;
  /** rows inserted inside the data (an empty one too: it moves what comes after it) */
  rowsInserted: number;
  rowsDeleted: number;
  colsInserted: number;
  colsDeleted: number;
  /*
   * The fields below are always set by the engine, each counted from what the
   * comparison lists (the tenth review): a page shows them as they are and
   * adds nothing up. Optional only so that counts built by hand still type.
   */
  /** rows holding something added past the end of the earlier version's data (StructuralChange.atEnd) */
  rowsAdded?: number;
  /** columns holding something added past the end of the earlier version's data */
  colsAdded?: number;
  /** formulas changed and not typed over: formula − hardcoded */
  formulaOnly?: number;
  /** rows and columns inserted or added at the end */
  linesInserted?: number;
  /** rows and columns deleted */
  linesDeleted?: number;
  /** what someone did to the cells and lines: every cell change but recalculated values, and every line inserted, added or deleted */
  edits?: number;
  /**
   * Entries listed: every cell change (recalculated values included) and
   * every line, one each, and on a sheet added, removed or renamed one for
   * that. On a workbook, the one count of changes (below)
   */
  changes?: number;
  /**
   * Records moved within the sheet (`SheetDiff.movedRows`), and how many of
   * them changed too. Their rows are counted deleted and inserted as well;
   * these say which of those are one record moved. Absent when none moved.
   */
  rowsMoved?: number;
  rowsMovedEdited?: number;
}

export interface SheetDiff {
  status: 'added' | 'removed' | 'renamed' | 'modified' | 'unchanged';
  oldName?: string;
  newName?: string;
  oldIndex?: number;
  newIndex?: number;
  rows: AxisEntry[];
  cols: AxisEntry[];
  changes: CellChange[];
  /** `changes` grouped into runs of adjacent cells that changed the same way */
  runs: ChangeRun[];
  structural: StructuralChange[];
  counts: DiffCounts;
  /** How this sheet's rows were matched between the versions; absent on added and removed sheets and on diffs saved before it. */
  rowMatching?: {
    /**
     * 'key': records paired by the value in one column (`key`);
     * 'content': identical rows anchor, the rest paired by likeness;
     * 'position': some rows paired by position because the work budget ran out
     */
    by: 'key' | 'content' | 'position';
    /**
     * the earlier version's rows (1-based, sorted) that another matching, about
     * as likely, reads as a different record; empty when matched by position
     */
    uncertain: number[];
    /** the earlier version's column that paired the rows, when by key; `named` when the person chose it */
    key?: KeyColumnFound & { named: boolean };
    /** the earlier version's columns that could key the rows: a value in every record, all text or all whole numbers, none twice, in both versions */
    keyable: Array<KeyColumnFound & { kind: 'text' | 'number' }>;
    /** a column the person chose that does not key the rows, and why; the rows are then matched as they would be without it */
    keyNotUsed: (KeyColumnFound & { why: KeyNotUsedReason }) | null;
  };
  /**
   * Records moved within the sheet (E5): the earlier version's row `from` is
   * the later version's row `to` (both 1-based, each once). The rows still
   * read as deleted and inserted in `rows`, `structural` and the counts;
   * this pairs them. `edited`: some cell of the record changed too, the
   * earlier version's columns in `differing` (sorted; never the key column
   * the rows were matched by). Absent when nothing moved.
   */
  movedRows?: MovedRow[];
}

/** A workbook diff: its sheets, and a list for each other kind of item (seam 6; absent from diffs saved before them). */
export interface WorkbookDiff extends Partial<WorkbookItemChanges> {
  /** cells of the later version marked not recalculated (CellModel.stale), as 'Sheet 1'!B4 */
  notRecalculated?: string[];
  sheets: SheetDiff[];
  counts: DiffCounts & {
    sheetsAdded: number;
    sheetsRemoved: number;
    sheetsRenamed: number;
    sheetsChanged: number;
    /** entries of the item lists (names, notes, validation, conditional formats, sheet order and visibility, tables), one each; always set by the engine */
    items?: number;
    /** phrases of alsoDifferent, one each; always set by the engine */
    alsoDifferent?: number;
    /**
     * The number of entries the comparison lists, the one count of changes
     * (review 9, item 12; the server takes it rather than adding up the others):
     * 0 exactly when the comparison lists nothing and its summary is "No changes".
     * Always set by the engine; optional only so that diffs built by hand still type.
     *
     * Counted: a sheet added, removed or renamed is one; every cell change, recalculated
     * values included (the summary names them), one each; every row or column
     * inserted or deleted, one each; every item of every item list (tables
     * included), one each; every phrase of alsoDifferent, one each. The sheets'
     * own `changes` add up to it with `items` and `alsoDifferent`
     */
    changes?: number;
  };
  summary: string;
  /**
   * What the later version holds otherwise than the earlier and no list
   * above has an item for, one phrase each ("column widths on “Sales”");
   * absent when there is nothing (also-different.ts)
   */
  alsoDifferent?: string[];
  /**
   * What the diff simplified because the work it would take was over budget,
   * one plain sentence each; absent when nothing was.
   */
  notices?: string[];
}

export interface DiffContext {
  match: WorkbookMatch;
  /** keyed by old sheet index */
  alignments: Map<number, SheetAlignment>;
  /** lower-cased old sheet name -> transform to new layout */
  transforms: Map<string, SheetTransform>;
}

/** The counts every list gives, each set by the engine. */
type ListedCounts = Required<Omit<DiffCounts, 'rowsMoved' | 'rowsMovedEdited'>> &
  Pick<DiffCounts, 'rowsMoved' | 'rowsMovedEdited'>;

/** The counts kept by kind; the others are worked out from them (`withTotals`). */
const KIND_COUNTS = [
  'input',
  'formula',
  'recalc',
  'format',
  'hardcoded',
  'rowsInserted',
  'rowsDeleted',
  'colsInserted',
  'colsDeleted',
  'rowsAdded',
  'colsAdded',
] as const;

function emptyCounts(changes = 0): ListedCounts {
  return withTotals(
    {
      input: 0,
      formula: 0,
      recalc: 0,
      format: 0,
      hardcoded: 0,
      rowsInserted: 0,
      rowsDeleted: 0,
      colsInserted: 0,
      colsDeleted: 0,
      rowsAdded: 0,
      colsAdded: 0,
    },
    changes,
  );
}

/** The counts that group others, from the counts by kind. */
function withTotals(counts: DiffCounts, changes: number): ListedCounts {
  const rowsAdded = counts.rowsAdded ?? 0;
  const colsAdded = counts.colsAdded ?? 0;
  const linesInserted = counts.rowsInserted + counts.colsInserted + rowsAdded + colsAdded;
  const linesDeleted = counts.rowsDeleted + counts.colsDeleted;
  return {
    ...counts,
    rowsAdded,
    colsAdded,
    formulaOnly: counts.formula - counts.hardcoded,
    linesInserted,
    linesDeleted,
    edits: counts.input + counts.formula + counts.format + linesInserted + linesDeleted,
    changes,
  };
}

function addCounts(total: DiffCounts, sheet: DiffCounts): void {
  for (const kind of KIND_COUNTS) total[kind] = (total[kind] ?? 0) + (sheet[kind] ?? 0);
}

/** Any change at all (`hardcoded` is a subset of `formula`). */
function hasChanges(counts: DiffCounts): boolean {
  const cells = counts.input + counts.formula + counts.recalc + counts.format;
  const lines =
    counts.rowsInserted +
    counts.rowsDeleted +
    counts.colsInserted +
    counts.colsDeleted +
    (counts.rowsAdded ?? 0) +
    (counts.colsAdded ?? 0);
  return cells + lines > 0;
}

/**
 * Old position -> new position (1-based, 0 when unpaired) and back, from an
 * alignment; past a version's end too, where `pastTheEnd` pairs positions.
 */
function positionMaps(pairs: AlignPair[]): { toNew: Int32Array; toOld: Int32Array } {
  let oldLength = 0;
  let newLength = 0;
  for (const pair of pairs) {
    if (pair.a !== null) oldLength = Math.max(oldLength, pair.a + 1);
    if (pair.b !== null) newLength = Math.max(newLength, pair.b + 1);
  }
  const toNew = new Int32Array(oldLength + 1);
  const toOld = new Int32Array(newLength + 1);
  for (const pair of pairs) {
    if (pair.a === null || pair.b === null) continue;
    toNew[pair.a + 1] = pair.b + 1;
    toOld[pair.b + 1] = pair.a + 1;
  }
  return { toNew, toOld };
}

function numbersFrom1(n: number): number[] {
  const out: number[] = [];
  for (let i = 1; i <= n; i++) out.push(i);
  return out;
}

/** A column the person chose to match a sheet's rows by (E5): the sheet as it was named, in any letters, and the column (1-based) in the earlier version. */
export interface RowKey {
  sheet: string;
  column: number;
}

/**
 * Match sheets and align each matched pair; the result can be reused for
 * several diffs. `givenRows`: an old sheet's row pairing decided already (by
 * its index), as a reading chosen in a conflict. `rowKeys`: the columns the
 * person chose to match sheets' rows by.
 */
export function buildDiffContext(
  a: WorkbookModel,
  b: WorkbookModel,
  givenRows?: ReadonlyMap<number, AlignPair[]>,
  rowKeys: readonly RowKey[] = [],
): DiffContext {
  const keyOf = new Map(rowKeys.map((key) => [key.sheet.toLowerCase(), key.column]));
  const match = matchSheets(a, b);
  // one budget for every sheet: a workbook of many sheets cannot multiply it
  const budget = new AlignBudget();
  const alignments = new Map<number, SheetAlignment>();
  const transforms = new Map<string, SheetTransform>();
  const renames = new Map<string, string>();
  for (const pair of match.pairs) {
    if (pair.a === null || pair.b === null) continue;
    const oldName = a.sheets[pair.a].name;
    const newName = b.sheets[pair.b].name;
    if (oldName !== newName) renames.set(oldName.toLowerCase(), newName);
  }
  for (const pair of match.pairs) {
    if (pair.a === null) continue;
    const sheetA = a.sheets[pair.a];
    if (pair.b === null) {
      transforms.set(sheetA.name.toLowerCase(), {
        newName: null,
        rows: AxisMap.identity(),
        cols: AxisMap.identity(),
      });
      continue;
    }
    const sheetB = b.sheets[pair.b];
    const alignment = alignSheets(
      sheetA,
      sheetB,
      renames,
      budget,
      givenRows?.get(pair.a),
      keyOf.get(sheetA.name.toLowerCase()),
    );
    alignments.set(pair.a, alignment);
    transforms.set(sheetA.name.toLowerCase(), {
      newName: sheetB.name,
      rows: axisMapFrom(alignment.rows, sheetA.rowCount, sheetB.rowCount),
      cols: axisMapFrom(alignment.cols, sheetA.colCount, sheetB.colCount),
    });
  }
  return { match, alignments, transforms };
}

/** The context's transforms with each row a record moved to (moves.ts), as the self-check reads them. */
function withRecordMoves(
  a: WorkbookModel,
  b: WorkbookModel,
  ctx: DiffContext,
): Map<string, SheetTransform> {
  const out = new Map(ctx.transforms);
  for (const [index, alignment] of ctx.alignments) {
    const sheet = a.sheets[index];
    const pair = ctx.match.pairs.find((one) => one.a === index);
    const target = pair?.b === null || pair?.b === undefined ? undefined : b.sheets[pair.b];
    const transform = out.get(sheet.name.toLowerCase());
    if (!target || !transform) continue;
    const moves = sideMoves(sheet, target, alignment.rows, alignment.cols, alignment.keys?.movedBy);
    if (!moves.size) continue;
    out.set(sheet.name.toLowerCase(), {
      ...transform,
      rows: transform.rows.withRecords(new Map([...moves].map(([row, move]) => [row, move.row]))),
    });
  }
  return out;
}

/**
 * The comparison of two versions. `ctx`: the sheets' matching and alignment,
 * built here when not given, by the columns the person chose to match rows by
 * (`options.rowKeys`, E5).
 */
export function diffWorkbooks(
  a: WorkbookModel,
  b: WorkbookModel,
  ctx?: DiffContext,
  options: { rowKeys?: readonly RowKey[] } = {},
): WorkbookDiff {
  ctx ??= buildDiffContext(a, b, undefined, options.rowKeys);
  const lookup = (name: string): SheetTransform | undefined =>
    ctx.transforms.get(name.toLowerCase());
  const volatile = volatileIn(b);
  const sheets: SheetDiff[] = [];
  let coarseSheets = 0;
  const residue = new Set<string>();
  for (const pair of ctx.match.pairs) {
    if (pair.a === null) sheets.push(addedSheet(b.sheets[pair.b], pair.b));
    else if (pair.b === null) sheets.push(removedSheet(a.sheets[pair.a], pair.a));
    else {
      const alignment = must(ctx.alignments.get(pair.a), 'every matched sheet has an alignment');
      if (alignment.coarse) coarseSheets++;
      sheets.push(
        diffSheet(
          a.sheets[pair.a],
          b.sheets[pair.b],
          alignment,
          lookup,
          pair.a,
          pair.b,
          volatile,
          residue,
        ),
      );
    }
  }
  sheets.sort((x, y) => sortPosition(x) - sortPosition(y));

  const counts: WorkbookDiff['counts'] = {
    ...emptyCounts(),
    items: 0,
    alsoDifferent: 0,
    sheetsAdded: 0,
    sheetsRemoved: 0,
    sheetsRenamed: 0,
    sheetsChanged: 0,
  };
  for (const sheet of sheets) {
    if (sheet.status === 'added') counts.sheetsAdded++;
    if (sheet.status === 'removed') counts.sheetsRemoved++;
    if (sheet.status === 'renamed') counts.sheetsRenamed++;
    if (hasChanges(sheet.counts)) counts.sheetsChanged++;
    addCounts(counts, sheet.counts);
    if (sheet.counts.rowsMoved) {
      counts.rowsMoved = (counts.rowsMoved ?? 0) + sheet.counts.rowsMoved;
      counts.rowsMovedEdited = (counts.rowsMovedEdited ?? 0) + (sheet.counts.rowsMovedEdited ?? 0);
    }
  }
  // what the workbook holds besides its cells (names, rules, filters, parts) is read over records:
  // a record a sort moved takes its row's ranges with it, so a sort alone changes none of them
  // (the nineteenth review, should 1); cells and formulas are compared by the rows as aligned
  const byRecords = withRecordMoves(a, b, ctx);
  const items = diffItems(a, b, (name) => byRecords.get(name.toLowerCase()));
  // what the packages hold differently beyond the models (residue.ts)
  const places = new Map<string, string[]>();
  const packages = residueDifferences(
    a.residue,
    b.residue,
    ctx.match.pairs.flatMap((pair) =>
      pair.a === null || pair.b === null
        ? []
        : [
            {
              a: a.sheets[pair.a].name,
              b: b.sheets[pair.b].name,
              sheetA: a.sheets[pair.a],
              sheetB: b.sheets[pair.b],
            },
          ],
    ),
    byRecords,
    DEFAULT_LIMITS.depth,
    places,
  );
  const others = [...new Set([...residue, ...alsoDifferent(a, b, ctx), ...packages])];
  const summary = [
    summarize(counts),
    summarizeItems(items),
    others.length ? `also different: ${others.join('; ')}` : undefined,
  ]
    .filter((part) => part !== undefined && part !== 'No changes')
    .join('; ');
  const diff: WorkbookDiff = { sheets, counts, summary: summary || 'No changes', ...items };
  if (others.length) diff.alsoDifferent = others;
  if (places.size) placesSaid.set(diff, places);
  diff.counts = {
    ...counts,
    ...withTotals(counts, workbookEntries(diff, items)),
    items: Object.values(items).reduce((sum, list) => sum + list.length, 0),
    alsoDifferent: others.length,
  };
  if (coarseSheets) diff.notices = [coarseNotice(coarseSheets)];
  // formulas of the later version that may be out of date (recalc.ts): never shown as current
  const stale = staleCells(b);
  if (stale.length) {
    diff.notRecalculated = stale.map((pos) => `${quoteSheetName(pos.sheet)}!${toA1(pos.r, pos.c)}`);
    diff.notices = [...(diff.notices ?? []), notRecalculatedNotice(stale)];
  }
  return diff;
}

/** The notice for sheets whose rows or columns were partly paired by position. */
function coarseNotice(sheets: number): string {
  const where = sheets === 1 ? 'one sheet' : `${sheets} sheets`;
  return `Some rows or columns of ${where} were matched by position rather than by content, because comparing them all would take too long, so a change listed there may compare two rows or columns that do not belong together.`;
}

/** Sheets are listed in their new order; a removed sheet comes right after its old neighbour. */
function sortPosition(sheet: SheetDiff): number {
  if (sheet.newIndex !== undefined) return sheet.newIndex;
  return must(sheet.oldIndex, 'a removed sheet has its old index') + 0.5;
}

function addedSheet(sheet: SheetModel, index: number): SheetDiff {
  return {
    status: 'added',
    newName: sheet.name,
    newIndex: index,
    rows: numbersFrom1(sheet.rowCount).map((r) => ({ old: null, new: r, status: 'inserted' })),
    cols: numbersFrom1(sheet.colCount).map((c) => ({ old: null, new: c, status: 'inserted' })),
    changes: [],
    runs: [],
    structural: [],
    counts: emptyCounts(1),
  };
}

function removedSheet(sheet: SheetModel, index: number): SheetDiff {
  return {
    status: 'removed',
    oldName: sheet.name,
    oldIndex: index,
    rows: numbersFrom1(sheet.rowCount).map((r) => ({ old: r, new: null, status: 'deleted' })),
    cols: numbersFrom1(sheet.colCount).map((c) => ({ old: c, new: null, status: 'deleted' })),
    changes: [],
    runs: [],
    structural: [],
    counts: emptyCounts(1),
  };
}

function axisEntry(pair: AlignPair, endB: number): AxisEntry {
  if (pair.a === null)
    return pair.b > endB
      ? { old: null, new: pair.b + 1, status: 'inserted', atEnd: true }
      : { old: null, new: pair.b + 1, status: 'inserted' };
  if (pair.b === null) return { old: pair.a + 1, new: null, status: 'deleted' };
  return { old: pair.a + 1, new: pair.b + 1, status: 'same' };
}

/** `{ atEnd: true }` for an inserted line past the last line both versions share. */
const atEnd = (line: number, end: number) => (line > end ? { atEnd: true as const } : {});

/** A sheet's rows and columns paired, with the lines past the end of the data as `pastTheEnd` has them. */
function endedAlignment(
  sheetA: SheetModel,
  sheetB: SheetModel,
  alignment: SheetAlignment,
): { rows: EndedPairs; cols: EndedPairs } {
  return {
    rows: pastTheEnd(
      alignment.rows,
      sheetA.rowCount,
      sheetB.rowCount,
      (line) => lineHolds(sheetA, 'row', line),
      (line) => lineHolds(sheetB, 'row', line),
    ),
    cols: pastTheEnd(
      alignment.cols,
      sheetA.colCount,
      sheetB.colCount,
      (line) => lineHolds(sheetA, 'col', line),
      (line) => lineHolds(sheetB, 'col', line),
    ),
  };
}

/**
 * Inserted and deleted rows and columns, empty ones inside the data too
 * (review 9, item 12): an empty column inserted moves every cell and table
 * after it. Past the end of the data only a line that holds something is
 * one, added at the end (the tenth review, must 5). Only a line that holds
 * something has a label.
 */
function structuralChanges(
  sheetA: SheetModel,
  sheetB: SheetModel,
  ended: { rows: EndedPairs; cols: EndedPairs },
): StructuralChange[] {
  const structural: StructuralChange[] = [];
  const labelled = (change: StructuralChange, label: string | undefined): StructuralChange =>
    label === undefined ? change : { ...change, label };
  for (const pair of ended.rows.pairs) {
    if (pair.a === null) {
      const index = pair.b + 1;
      const label = lineHolds(sheetB, 'row', index) ? rowLabel(sheetB, index) : undefined;
      structural.push(
        labelled({ kind: 'row-inserted', index, ...atEnd(pair.b, ended.rows.endB) }, label),
      );
    } else if (pair.b === null) {
      const index = pair.a + 1;
      const label = lineHolds(sheetA, 'row', index) ? rowLabel(sheetA, index) : undefined;
      structural.push(labelled({ kind: 'row-deleted', index }, label));
    }
  }
  for (const pair of ended.cols.pairs) {
    if (pair.a === null) {
      const index = pair.b + 1;
      const label = lineHolds(sheetB, 'col', index)
        ? colLabel(sheetB, index, sheetB.rowCount + 1)
        : undefined;
      structural.push(
        labelled({ kind: 'col-inserted', index, ...atEnd(pair.b, ended.cols.endB) }, label),
      );
    } else if (pair.b === null) {
      const index = pair.a + 1;
      const label = lineHolds(sheetA, 'col', index)
        ? colLabel(sheetA, index, sheetA.rowCount + 1)
        : undefined;
      structural.push(labelled({ kind: 'col-deleted', index }, label));
    }
  }
  return structural;
}

/** A sheet's counts, from what its diff lists; `own` is 1 for a sheet renamed, which is listed too. */
function sheetCountsOf(
  changes: CellChange[],
  structural: StructuralChange[],
  own: number,
): ListedCounts {
  const counts: DiffCounts = emptyCounts();
  for (const change of changes) {
    counts[change.type]++;
    if (change.hardcoded) counts.hardcoded++;
  }
  const field = {
    'row-inserted': 'rowsInserted',
    'row-deleted': 'rowsDeleted',
    'col-inserted': 'colsInserted',
    'col-deleted': 'colsDeleted',
  } as const;
  for (const line of structural) {
    if (line.atEnd && line.kind === 'row-inserted') counts.rowsAdded = (counts.rowsAdded ?? 0) + 1;
    else if (line.atEnd && line.kind === 'col-inserted')
      counts.colsAdded = (counts.colsAdded ?? 0) + 1;
    else counts[field[line.kind]]++;
  }
  return withTotals(counts, own + changes.length + structural.length);
}

function diffSheet(
  sheetA: SheetModel,
  sheetB: SheetModel,
  alignment: SheetAlignment,
  lookup: (sheetName: string) => SheetTransform | undefined,
  indexA: number,
  indexB: number,
  volatile: (formula: string) => boolean,
  /** what differs at paired cells that no change says, one phrase each (also-different.ts) */
  residue: Set<string>,
): SheetDiff {
  const ended = endedAlignment(sheetA, sheetB, alignment);
  const structural = structuralChanges(sheetA, sheetB, ended);
  const changes: CellChange[] = [];
  const rows = positionMaps(ended.rows.pairs);
  const cols = positionMaps(ended.cols.pairs);
  const compare = (oldR: number, oldC: number, newR: number, newC: number): void => {
    const before = getCell(sheetA, oldR, oldC);
    const after = getCell(sheetB, newR, newC);
    // the one answer to whether the format changed, all it says (cell-format.ts)
    const formatChanged = formatsDiffer(
      { sheet: sheetA, r: oldR, c: oldC },
      { sheet: sheetB, r: newR, c: newC },
    );
    const classification = classify(before, after, sheetA.name, lookup, volatile, formatChanged);
    if (!classification) {
      residueAt(before, after, sheetB.name, volatile, residue);
      return;
    }
    // a cell cleared with its formatting, or typed with a new one, changed its format too (an
    // absent cell has none): the self-check holds that change to the three-way rule as well
    const formatToo = classification.type !== 'format' && formatChanged;
    changes.push({
      type: classification.type,
      hardcoded: classification.hardcoded || undefined,
      formatToo: formatToo || undefined,
      oldR,
      oldC,
      newR,
      newC,
      oldAddr: toA1(oldR, oldC),
      newAddr: toA1(newR, newC),
      before: snapshot(before),
      after: snapshot(after),
      label: cellLabel(sheetB, newR, newC) ?? cellLabel(sheetA, oldR, oldC),
    });
  };
  // every paired position holding a cell on either side, each once: the old cells, then new cells where no old one is
  for (const cell of cellList(sheetA)) {
    const newR = rows.toNew[cell.r] ?? 0;
    const newC = cols.toNew[cell.c] ?? 0;
    if (newR && newC) compare(cell.r, cell.c, newR, newC);
  }
  for (const cell of cellList(sheetB)) {
    const oldR = rows.toOld[cell.r] ?? 0;
    const oldC = cols.toOld[cell.c] ?? 0;
    if (oldR && oldC && !getCell(sheetA, oldR, oldC)) compare(oldR, oldC, cell.r, cell.c);
  }
  changes.sort(
    (p, q) =>
      p.newR - q.newR || p.newC - q.newC || CHANGE_TYPE_ORDER[p.type] - CHANGE_TYPE_ORDER[q.type],
  );
  const movedRows = movedRowsOf(sheetA, sheetB, alignment);
  let status: SheetDiff['status'] = 'unchanged';
  if (sheetA.name !== sheetB.name) status = 'renamed';
  else if (changes.length + structural.length > 0) status = 'modified';
  return {
    status,
    oldName: sheetA.name,
    newName: sheetB.name,
    oldIndex: indexA,
    newIndex: indexB,
    rows: ended.rows.pairs.map((pair) => axisEntry(pair, ended.rows.endB)),
    cols: ended.cols.pairs.map((pair) => axisEntry(pair, ended.cols.endB)),
    changes,
    runs: groupRuns(changes, sheetB),
    structural,
    counts: {
      ...sheetCountsOf(changes, structural, status === 'renamed' ? 1 : 0),
      ...(movedRows
        ? {
            rowsMoved: movedRows.length,
            rowsMovedEdited: movedRows.filter((move) => move.edited).length,
          }
        : {}),
    },
    rowMatching: rowMatchingOf(alignment),
    ...(movedRows ? { movedRows } : {}),
  };
}

/** A record moved within a sheet (`SheetDiff.movedRows`). */
export interface MovedRow {
  from: number;
  to: number;
  edited: boolean;
  /** the row's label in the earlier version, as `StructuralChange.label` */
  label?: string;
  /** when edited: the earlier version's columns whose cell changed */
  differing?: KeyColumnFound[];
}

/**
 * The records a sheet's later version moved (moves.ts, as the merge reads
 * them), each with the columns of it that changed. A column's header is the
 * text in the sheet's header row: its first row holding anything, when that
 * row holds only text and a row below holds something else.
 */
function movedRowsOf(
  sheetA: SheetModel,
  sheetB: SheetModel,
  alignment: SheetAlignment,
): MovedRow[] | undefined {
  const moves = sideMoves(sheetA, sheetB, alignment.rows, alignment.cols, alignment.keys?.movedBy);
  if (!moves.size) return undefined;
  const columns: Array<[number, number]> = [];
  for (const pair of alignment.cols)
    if (pair.a !== null && pair.b !== null) columns.push([pair.a + 1, pair.b + 1]);
  const keyColumn = alignment.keys?.movedBy?.a;
  const head = headerRowOf(sheetA);
  const headerOf = (column: number): string => {
    if (head === undefined) return '';
    const cell = sheetA.cells[`${head}:${column}`];
    return cell && !cell.formula && typeof cell.value === 'string' ? cell.value : '';
  };
  const out: MovedRow[] = [];
  for (const [from, move] of [...moves].toSorted((x, y) => x[0] - y[0])) {
    const differing: KeyColumnFound[] = [];
    for (const [colA, colB] of columns) {
      if (colA === keyColumn) continue;
      const before = cellText(sheetA.cells[`${from}:${colA}`]);
      const after = cellText(sheetB.cells[`${move.row}:${colB}`]);
      if (before !== after) differing.push({ column: colA, header: headerOf(colA) });
    }
    const label = lineHolds(sheetA, 'row', from) ? rowLabel(sheetA, from) : undefined;
    out.push({
      from,
      to: move.row,
      edited: differing.length > 0,
      ...(label === undefined ? {} : { label }),
      ...(differing.length ? { differing } : {}),
    });
  }
  return out;
}

/** The sheet's header row (1-based): its first row holding anything, when only text, with a row below holding something else. */
function headerRowOf(sheet: SheetModel): number | undefined {
  let first: number | undefined;
  for (const cell of cellList(sheet))
    if (!isEmptyValue(cell) && (first === undefined || cell.r < first)) first = cell.r;
  if (first === undefined) return undefined;
  let onlyText = true;
  let otherBelow = false;
  for (const cell of cellList(sheet)) {
    if (isEmptyValue(cell)) continue;
    const text = !cell.formula && typeof cell.value === 'string';
    if (cell.r === first && !text) onlyText = false;
    if (cell.r > first && !text) otherBelow = true;
  }
  return onlyText && otherBelow ? first : undefined;
}

function isEmptyValue(cell: CellModel): boolean {
  return !cell.formula && (cell.value === null || cell.value === undefined || cell.value === '');
}

/** How a sheet's rows were matched (E5), from its alignment. */
function rowMatchingOf(alignment: SheetAlignment): NonNullable<SheetDiff['rowMatching']> {
  const keys = alignment.keys;
  const used = keys?.used;
  return {
    by: alignment.coarse?.rows ? 'position' : used ? 'key' : 'content',
    uncertain: [...new Set((alignment.disputes ?? []).flatMap((dispute) => dispute.rows))].toSorted(
      (x, y) => x - y,
    ),
    ...(used && !alignment.coarse?.rows ? { key: { ...used } } : {}),
    keyable: (keys?.keyable ?? []).map((one) => ({ ...one })),
    keyNotUsed: keys?.notUsed ? { ...keys.notUsed } : null,
  };
}

/** What two paired cells the comparison calls the same still differ in, if anything. */
function residueAt(
  before: CellModel | undefined,
  after: CellModel | undefined,
  sheet: string,
  volatile: (formula: string) => boolean,
  residue: Set<string>,
): void {
  if (!before || !after) return;
  if (
    Boolean(before.array) !== Boolean(after.array) ||
    (before.spill ?? '') !== (after.spill ?? '')
  )
    residue.add(`array formulas on ${sheet}`);
  if (
    before.formula &&
    after.formula &&
    volatile(after.formula) &&
    !sameComputed(before.value, after.value)
  )
    residue.add(`values of formulas recalculated every time (NOW, RAND and the like) on ${sheet}`);
}

/** " (all replaced by typed numbers)" and the like, after the formula count. */
function hardcodedNote(counts: DiffCounts): string {
  if (!counts.hardcoded) return '';
  let which: string;
  if (counts.hardcoded !== counts.formula) which = `${counts.hardcoded} replaced`;
  else if (counts.hardcoded === 1) which = 'replaced';
  else which = 'all replaced';
  return ` (${which} by typed numbers)`;
}

/** The number of entries `diff` lists (WorkbookDiff.counts.changes). */
function workbookEntries(diff: WorkbookDiff, items: WorkbookItemChanges): number {
  let entries = diff.alsoDifferent?.length ?? 0;
  for (const sheet of diff.sheets) {
    if (sheet.status === 'added' || sheet.status === 'removed' || sheet.status === 'renamed')
      entries++;
    entries += sheet.changes.length + sheet.structural.length;
  }
  for (const list of Object.values(items)) entries += list.length;
  return entries;
}

/** "2 records moved", "1 record moved and edited", "3 records moved (1 edited)". */
function movedNote(moved: number, edited: number): string {
  if (!edited) return `${plural(moved, 'record')} moved`;
  if (edited === moved) return `${plural(moved, 'record')} moved and edited`;
  return `${plural(moved, 'record')} moved (${edited} edited)`;
}

/** One line for a change list header, e.g. "3 cells changed on 1 sheet: 3 recalculated; 1 row inserted". */
function summarize(counts: WorkbookDiff['counts']): string {
  const cells = counts.input + counts.formula + counts.recalc + counts.format;
  const parts: string[] = [];
  const kinds: string[] = [];
  if (counts.input) kinds.push(plural(counts.input, 'input'));
  if (counts.formula) kinds.push(plural(counts.formula, 'formula') + hardcodedNote(counts));
  if (counts.recalc) kinds.push(`${counts.recalc} recalculated`);
  if (counts.format) kinds.push(`${counts.format} formatting`);
  if (cells) {
    parts.push(
      `${plural(cells, 'cell')} changed on ${plural(counts.sheetsChanged, 'sheet')}: ${kinds.join(', ')}`,
    );
  }
  const structure: string[] = [];
  if (counts.rowsInserted) structure.push(`${plural(counts.rowsInserted, 'row')} inserted`);
  if (counts.rowsAdded) structure.push(`${plural(counts.rowsAdded, 'row')} added at the end`);
  if (counts.rowsDeleted) structure.push(`${plural(counts.rowsDeleted, 'row')} deleted`);
  // of those, records moved: one record, its row deleted at one place and added at another
  if (counts.rowsMoved) structure.push(movedNote(counts.rowsMoved, counts.rowsMovedEdited ?? 0));
  if (counts.colsInserted) structure.push(`${plural(counts.colsInserted, 'column')} inserted`);
  if (counts.colsAdded) structure.push(`${plural(counts.colsAdded, 'column')} added at the end`);
  if (counts.colsDeleted) structure.push(`${plural(counts.colsDeleted, 'column')} deleted`);
  if (counts.sheetsAdded) structure.push(`${plural(counts.sheetsAdded, 'sheet')} added`);
  if (counts.sheetsRemoved) structure.push(`${plural(counts.sheetsRemoved, 'sheet')} removed`);
  if (counts.sheetsRenamed) structure.push(`${plural(counts.sheetsRenamed, 'sheet')} renamed`);
  if (structure.length) parts.push(structure.join(', '));
  return parts.length ? parts.join('; ') : 'No changes';
}
