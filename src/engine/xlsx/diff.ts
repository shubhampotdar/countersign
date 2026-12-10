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
import { AlignBudget, type AlignPair } from '../common/align';
import { must } from '../common/must';
import { plural } from '../common/text';
import type { WorkbookItemChanges } from '../items';
import { quoteSheetName, toA1 } from './a1';
import { notRecalculatedNotice, staleCells } from './recalc';
import { alsoDifferent } from './also-different';
import { diffItems, summarizeItems } from './items-diff';
import {
  alignSheets,
  axisMapFrom,
  matchSheets,
  type SheetAlignment,
  type WorkbookMatch,
} from './align';
import {
  CHANGE_TYPE_ORDER,
  classify,
  formatDiffers,
  snapshot,
  volatileIn,
  type CellChange,
} from './classify';
import { AxisMap, type SheetTransform } from './formula';
import { cellLabel, colLabel, rowLabel } from './labels';
import { groupRuns, type ChangeRun } from './runs';
import { getCell, linesOf, type CellModel, type SheetModel, type WorkbookModel } from './types';
import { sameComputed } from './values';

export interface AxisEntry {
  old: number | null;
  new: number | null;
  status: 'same' | 'inserted' | 'deleted';
}

export interface StructuralChange {
  kind: 'row-inserted' | 'row-deleted' | 'col-inserted' | 'col-deleted';
  /** Row/column number in the new sheet (inserted) or old sheet (deleted). */
  index: number;
  label?: string;
}

export interface DiffCounts {
  input: number;
  formula: number;
  recalc: number;
  format: number;
  /** formulas replaced by typed numbers (a subset of `formula`) */
  hardcoded: number;
  rowsInserted: number;
  rowsDeleted: number;
  colsInserted: number;
  colsDeleted: number;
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
    /**
     * The number of entries the comparison lists, the one count of changes
     * (review 9, item 12; the server takes it rather than adding up the others):
     * 0 exactly when the comparison lists nothing and its summary is "No changes".
     * Always set by the engine; optional only so that diffs built by hand still type.
     *
     * Counted: a sheet added, removed or renamed is one; every cell change, recalculated
     * values included (the summary names them), one each; every row or column
     * inserted or deleted, one each; every item of every item list (tables
     * included), one each; every phrase of alsoDifferent, one each
     */
    changes?: number;
  };
  summary: string;
  /**
   * What the later version holds otherwise than the earlier and no list
   * above has an item for, one phrase each ("column widths on Sales");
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

function emptyCounts(): DiffCounts {
  return {
    input: 0,
    formula: 0,
    recalc: 0,
    format: 0,
    hardcoded: 0,
    rowsInserted: 0,
    rowsDeleted: 0,
    colsInserted: 0,
    colsDeleted: 0,
  };
}

function addCounts(total: DiffCounts, sheet: DiffCounts): void {
  total.input += sheet.input;
  total.formula += sheet.formula;
  total.recalc += sheet.recalc;
  total.format += sheet.format;
  total.hardcoded += sheet.hardcoded;
  total.rowsInserted += sheet.rowsInserted;
  total.rowsDeleted += sheet.rowsDeleted;
  total.colsInserted += sheet.colsInserted;
  total.colsDeleted += sheet.colsDeleted;
}

/** Any change at all (`hardcoded` is a subset of `formula`). */
function hasChanges(counts: DiffCounts): boolean {
  const cells = counts.input + counts.formula + counts.recalc + counts.format;
  const lines = counts.rowsInserted + counts.rowsDeleted + counts.colsInserted + counts.colsDeleted;
  return cells + lines > 0;
}

/** Old position -> new position (1-based, 0 when unpaired) and back, from an alignment. */
function positionMaps(
  pairs: AlignPair[],
  oldLength: number,
  newLength: number,
): { toNew: Int32Array; toOld: Int32Array } {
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

/** Match sheets and align each matched pair; the result can be reused for several diffs. */
export function buildDiffContext(a: WorkbookModel, b: WorkbookModel): DiffContext {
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
    const alignment = alignSheets(sheetA, sheetB, renames, budget);
    alignments.set(pair.a, alignment);
    transforms.set(sheetA.name.toLowerCase(), {
      newName: sheetB.name,
      rows: axisMapFrom(alignment.rows, sheetA.rowCount, sheetB.rowCount),
      cols: axisMapFrom(alignment.cols, sheetA.colCount, sheetB.colCount),
    });
  }
  return { match, alignments, transforms };
}

export function diffWorkbooks(
  a: WorkbookModel,
  b: WorkbookModel,
  ctx: DiffContext = buildDiffContext(a, b),
): WorkbookDiff {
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
  }
  const items = diffItems(a, b, lookup);
  const others = [...residue, ...alsoDifferent(a, b, ctx)];
  const summary = [
    summarize(counts),
    summarizeItems(items),
    others.length ? `also different: ${others.join('; ')}` : undefined,
  ]
    .filter((part) => part !== undefined && part !== 'No changes')
    .join('; ');
  const diff: WorkbookDiff = { sheets, counts, summary: summary || 'No changes', ...items };
  if (others.length) diff.alsoDifferent = others;
  counts.changes = workbookEntries(diff, items);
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
    counts: emptyCounts(),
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
    counts: emptyCounts(),
  };
}

function axisEntry(pair: AlignPair): AxisEntry {
  if (pair.a === null) return { old: null, new: pair.b + 1, status: 'inserted' };
  if (pair.b === null) return { old: pair.a + 1, new: null, status: 'deleted' };
  return { old: pair.a + 1, new: pair.b + 1, status: 'same' };
}

/**
 * Inserted and deleted rows and columns, empty ones too (review 9, item
 * 12): an empty column inserted moves every cell and table after it. Only
 * one that holds something has a label.
 */
function structuralChanges(
  sheetA: SheetModel,
  sheetB: SheetModel,
  alignment: SheetAlignment,
): StructuralChange[] {
  const structural: StructuralChange[] = [];
  const linesA = linesOf(sheetA);
  const linesB = linesOf(sheetB);
  const labelled = (change: StructuralChange, label: string | undefined): StructuralChange =>
    label === undefined ? change : { ...change, label };
  for (const pair of alignment.rows) {
    if (pair.a === null) {
      const index = pair.b + 1;
      const label = linesB.rows.has(index) ? rowLabel(sheetB, index) : undefined;
      structural.push(labelled({ kind: 'row-inserted', index }, label));
    } else if (pair.b === null) {
      const index = pair.a + 1;
      const label = linesA.rows.has(index) ? rowLabel(sheetA, index) : undefined;
      structural.push(labelled({ kind: 'row-deleted', index }, label));
    }
  }
  for (const pair of alignment.cols) {
    if (pair.a === null) {
      const index = pair.b + 1;
      const label = linesB.cols.has(index)
        ? colLabel(sheetB, index, sheetB.rowCount + 1)
        : undefined;
      structural.push(labelled({ kind: 'col-inserted', index }, label));
    } else if (pair.b === null) {
      const index = pair.a + 1;
      const label = linesA.cols.has(index)
        ? colLabel(sheetA, index, sheetA.rowCount + 1)
        : undefined;
      structural.push(labelled({ kind: 'col-deleted', index }, label));
    }
  }
  return structural;
}

/** A sheet's counts, from what its diff lists. */
function sheetCountsOf(changes: CellChange[], structural: StructuralChange[]): DiffCounts {
  const counts = emptyCounts();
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
  for (const line of structural) counts[field[line.kind]]++;
  return counts;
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
  const structural = structuralChanges(sheetA, sheetB, alignment);
  const changes: CellChange[] = [];
  const rows = positionMaps(alignment.rows, sheetA.rowCount, sheetB.rowCount);
  const cols = positionMaps(alignment.cols, sheetA.colCount, sheetB.colCount);
  const compare = (oldR: number, oldC: number, newR: number, newC: number): void => {
    const before = getCell(sheetA, oldR, oldC);
    const after = getCell(sheetB, newR, newC);
    const classification = classify(before, after, sheetA.name, lookup, volatile);
    if (!classification) {
      residueAt(before, after, sheetB.name, volatile, residue);
      return;
    }
    const formatToo =
      classification.type !== 'format' &&
      before !== undefined &&
      after !== undefined &&
      formatDiffers(before, after);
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
  for (const cell of Object.values(sheetA.cells)) {
    const newR = rows.toNew[cell.r] ?? 0;
    const newC = cols.toNew[cell.c] ?? 0;
    if (newR && newC) compare(cell.r, cell.c, newR, newC);
  }
  for (const cell of Object.values(sheetB.cells)) {
    const oldR = rows.toOld[cell.r] ?? 0;
    const oldC = cols.toOld[cell.c] ?? 0;
    if (oldR && oldC && !getCell(sheetA, oldR, oldC)) compare(oldR, oldC, cell.r, cell.c);
  }
  changes.sort(
    (p, q) =>
      p.newR - q.newR || p.newC - q.newC || CHANGE_TYPE_ORDER[p.type] - CHANGE_TYPE_ORDER[q.type],
  );
  let status: SheetDiff['status'] = 'unchanged';
  if (sheetA.name !== sheetB.name) status = 'renamed';
  else if (changes.length + structural.length > 0) status = 'modified';
  return {
    status,
    oldName: sheetA.name,
    newName: sheetB.name,
    oldIndex: indexA,
    newIndex: indexB,
    rows: alignment.rows.map(axisEntry),
    cols: alignment.cols.map(axisEntry),
    changes,
    runs: groupRuns(changes, sheetB),
    structural,
    counts: sheetCountsOf(changes, structural),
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
  if (counts.rowsDeleted) structure.push(`${plural(counts.rowsDeleted, 'row')} deleted`);
  if (counts.colsInserted) structure.push(`${plural(counts.colsInserted, 'column')} inserted`);
  if (counts.colsDeleted) structure.push(`${plural(counts.colsDeleted, 'column')} deleted`);
  if (counts.sheetsAdded) structure.push(`${plural(counts.sheetsAdded, 'sheet')} added`);
  if (counts.sheetsRemoved) structure.push(`${plural(counts.sheetsRemoved, 'sheet')} removed`);
  if (counts.sheetsRenamed) structure.push(`${plural(counts.sheetsRenamed, 'sheet')} renamed`);
  if (structure.length) parts.push(structure.join(', '));
  return parts.length ? parts.join('; ') : 'No changes';
}
