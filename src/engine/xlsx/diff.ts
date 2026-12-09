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
 */
import type { AlignPair } from '../common/align';
import { must } from '../common/must';
import { plural } from '../common/text';
import { toA1 } from './a1';
import {
  alignSheets,
  axisMapFrom,
  matchSheets,
  pairedPositions,
  type SheetAlignment,
  type WorkbookMatch,
} from './align';
import { CHANGE_TYPE_ORDER, classify, formatDiffers, snapshot, type CellChange } from './classify';
import { AxisMap, type SheetTransform } from './formula';
import { cellLabel, colLabel, rowLabel } from './labels';
import { groupRuns, type ChangeRun } from './runs';
import { getCell, type SheetModel, type WorkbookModel } from './types';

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

export interface WorkbookDiff {
  sheets: SheetDiff[];
  counts: DiffCounts & {
    sheetsAdded: number;
    sheetsRemoved: number;
    sheetsRenamed: number;
    sheetsChanged: number;
  };
  summary: string;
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

function numbersFrom1(n: number): number[] {
  const out: number[] = [];
  for (let i = 1; i <= n; i++) out.push(i);
  return out;
}

/** Match sheets and align each matched pair; the result can be reused for several diffs. */
export function buildDiffContext(a: WorkbookModel, b: WorkbookModel): DiffContext {
  const match = matchSheets(a, b);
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
    const alignment = alignSheets(sheetA, sheetB, renames);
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
  const sheets: SheetDiff[] = [];
  for (const pair of ctx.match.pairs) {
    if (pair.a === null) sheets.push(addedSheet(b.sheets[pair.b], pair.b));
    else if (pair.b === null) sheets.push(removedSheet(a.sheets[pair.a], pair.a));
    else {
      const alignment = must(ctx.alignments.get(pair.a), 'every matched sheet has an alignment');
      sheets.push(diffSheet(a.sheets[pair.a], b.sheets[pair.b], alignment, lookup, pair.a, pair.b));
    }
  }
  sheets.sort((x, y) => sortPosition(x) - sortPosition(y));

  const counts = {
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
  return { sheets, counts, summary: summarize(counts) };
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

/** Inserted and deleted rows and columns that hold something (empty ones are not worth listing). */
function structuralChanges(
  sheetA: SheetModel,
  sheetB: SheetModel,
  alignment: SheetAlignment,
  counts: DiffCounts,
): StructuralChange[] {
  const structural: StructuralChange[] = [];
  for (const pair of alignment.rows) {
    if (pair.a === null && rowHasContent(sheetB, pair.b + 1)) {
      counts.rowsInserted++;
      const index = pair.b + 1;
      structural.push({ kind: 'row-inserted', index, label: rowLabel(sheetB, index) });
    } else if (pair.b === null && rowHasContent(sheetA, pair.a + 1)) {
      counts.rowsDeleted++;
      const index = pair.a + 1;
      structural.push({ kind: 'row-deleted', index, label: rowLabel(sheetA, index) });
    }
  }
  for (const pair of alignment.cols) {
    if (pair.a === null && colHasContent(sheetB, pair.b + 1)) {
      counts.colsInserted++;
      const index = pair.b + 1;
      const label = colLabel(sheetB, index, sheetB.rowCount + 1);
      structural.push({ kind: 'col-inserted', index, label });
    } else if (pair.b === null && colHasContent(sheetA, pair.a + 1)) {
      counts.colsDeleted++;
      const index = pair.a + 1;
      const label = colLabel(sheetA, index, sheetA.rowCount + 1);
      structural.push({ kind: 'col-deleted', index, label });
    }
  }
  return structural;
}

function diffSheet(
  sheetA: SheetModel,
  sheetB: SheetModel,
  alignment: SheetAlignment,
  lookup: (sheetName: string) => SheetTransform | undefined,
  indexA: number,
  indexB: number,
): SheetDiff {
  const counts = emptyCounts();
  const structural = structuralChanges(sheetA, sheetB, alignment, counts);
  const changes: CellChange[] = [];
  const colPairs = pairedPositions(alignment.cols);
  for (const [oldR, newR] of pairedPositions(alignment.rows)) {
    for (const [oldC, newC] of colPairs) {
      const before = getCell(sheetA, oldR, oldC);
      const after = getCell(sheetB, newR, newC);
      if (!before && !after) continue;
      const classification = classify(before, after, sheetA.name, lookup);
      if (!classification) continue;
      counts[classification.type]++;
      if (classification.hardcoded) counts.hardcoded++;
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
    }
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
    counts,
  };
}

export function rowHasContent(sheet: SheetModel, r: number): boolean {
  for (let c = 1; c <= sheet.colCount; c++) if (getCell(sheet, r, c)) return true;
  return false;
}

function colHasContent(sheet: SheetModel, c: number): boolean {
  for (let r = 1; r <= sheet.rowCount; r++) if (getCell(sheet, r, c)) return true;
  return false;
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
