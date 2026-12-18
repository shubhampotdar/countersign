/**
 * A merge that proves itself.
 *
 * After the merged file M has been written (and parsed back from its bytes),
 * re-diff it independently against each side:
 *   - every change the draft made (base -> draft) must be present in M,
 *     and every difference between Main and M must be one of those changes;
 *   - symmetrically, every change Main made must be present in M, and every
 *     difference between the draft and M must be one of Main's changes;
 *   - except where a conflict was decided by a person (recorded decisions).
 * Anything left over ("residue") means the merge or the writer lost or
 * invented something, and the merge is refused.
 */
import { faultResidue } from '../common/written-faults';
import { must } from '../common/must';
import type { MergeConflict, SelfCheckResult } from '../types';
import { colToLetters, lettersToCol, toA1 } from './a1';
import { partPlace, partsDiffering } from './parts';
import type { CellChange } from './classify';
import { formatsDiffer } from './cell-format';
import {
  buildDiffContext,
  diffWorkbooks,
  placesListed,
  type DiffContext,
  type SheetDiff,
  type WorkbookDiff,
} from './diff';
import { onlyMoved, scanRefs, transformFormula, type SheetTransform } from './formula';
import { originOf, recordsCovered, type RecordsRead } from './range-records';
import { sideMoves } from './moves';
import { spilledCells } from './align';
import { rowLabel } from './labels';
import { movedRows } from './moved-rows';
import {
  cellKey,
  getCell,
  isEmptyCell,
  linesOf,
  type CellModel,
  type SheetLines,
  type SheetModel,
  type WorkbookModel,
  cellList,
  listingCells,
} from './types';
import { formatValue, sameConstant } from './values';
import { checkItems } from './items-check';
import { gridResidue } from './grid-check';
import { checkRecordsByKey } from './record-check';
import type { MergePlan } from './plan';
import { planLayout } from './plan-layout';
import { tableNaming, withTablesBroken, type AddedRename } from './renames';
import { sameRuns } from './rich-text';

/** What a message shows of a cell. */
type Shown = Pick<CellModel, 'formula' | 'value' | 'text' | 'numFmt'>;

function show(cell: Shown | undefined): string {
  if (!cell || isEmptyCell(cell)) return '(empty)';
  if (cell.formula) return `=${cell.formula}`;
  return cell.text ?? formatValue(cell.value, cell.numFmt);
}

type Lookup = (sheetName: string) => SheetTransform | undefined;

/** The last row and column of the starting point's sheet in the merged one, by merged sheet name (lower-cased). */
type PastBase = (mergedSheet: string) => { rows: number; cols: number } | undefined;

/**
 * Whether the merged formula is `expected` (a side's, moved into merged
 * coordinates) but for ranges carried through the lines added past the
 * starting point's end (the tenth review, should 3): each range that differs
 * keeps its start and its other axis, and its end, already past the starting
 * point's last line on its sheet, reaches further, still past it.
 */
function carriedThroughRun(
  expected: string,
  merged: string,
  ownSheet: string,
  past: PastBase,
): boolean {
  const a = scanRefs(expected);
  const b = scanRefs(merged);
  if (!a.length || a.length !== b.length) return false;
  const outside = (text: string, refs: typeof a) =>
    refs
      .reduceRight((out, ref) => out.slice(0, ref.start) + '\u0000' + out.slice(ref.end), text)
      .replace(/\s+/g, '')
      .toUpperCase();
  if (outside(expected, a) !== outside(merged, b)) return false;
  let carried = false;
  for (const [k, x] of a.entries()) {
    const y = b[k];
    if (expected.slice(x.start, x.end).toUpperCase() === merged.slice(y.start, y.end).toUpperCase())
      continue;
    const sheet = (x.sheet ?? ownSheet).toLowerCase();
    const limit = past(sheet);
    if (!limit || x.kind !== 'range' || y.kind !== 'range') return false;
    if (sheet !== (y.sheet ?? ownSheet).toLowerCase()) return false;
    const rows =
      x.r1 === y.r1 && x.c1 === y.c1 && x.c2 === y.c2 && x.r2 > limit.rows && y.r2 > x.r2;
    const cols =
      x.r1 === y.r1 && x.r2 === y.r2 && x.c1 === y.c1 && x.c2 > limit.cols && y.c2 > x.c2;
    if (!rows && !cols) return false;
    carried = true;
  }
  return carried;
}

/** Whether two spilled cells are the same place of the same array: its first cell moved to the other's, the same offset from it. */
function sameArrayPlace(
  anchor: Pick<CellModel, 'r' | 'c'>,
  cell: Pick<CellModel, 'r' | 'c'>,
  mergedAnchor: Pick<CellModel, 'r' | 'c'>,
  mergedCell: Pick<CellModel, 'r' | 'c'>,
  transform: SheetTransform | undefined,
): boolean {
  const r = transform ? transform.rows.get(anchor.r) : anchor.r;
  const c = transform ? transform.cols.get(anchor.c) : anchor.c;
  return (
    r === mergedAnchor.r &&
    c === mergedAnchor.c &&
    cell.r - anchor.r === mergedCell.r - mergedAnchor.r &&
    cell.c - anchor.c === mergedCell.c - mergedAnchor.c
  );
}

/** Whether a side's cell and the merged cell hold the same thing, the side's formula moved into merged coordinates. */
function sameContent(
  sideCell: CellModel | undefined,
  sideSheet: string,
  lookup: Lookup,
  mergedCell: CellModel | undefined,
  names: (formula: string) => string = (formula) => formula,
): boolean {
  const sideEmpty = isEmptyCell(sideCell);
  const mergedEmpty = isEmptyCell(mergedCell);
  if (sideEmpty || mergedEmpty || !sideCell || !mergedCell) return sideEmpty && mergedEmpty;
  if (sideCell.formula || mergedCell.formula) {
    if (!sideCell.formula || !mergedCell.formula) return false;
    return onlyMoved(names(sideCell.formula), sideSheet, lookup, mergedCell.formula);
  }
  // two constants: the same number only, and the same rich text runs
  return sameConstant(sideCell.value, mergedCell.value) && sameRuns(sideCell.runs, mergedCell.runs);
}

/** The conflicts a person decided, in the forms the checks look them up by. */
interface Decisions {
  /** `mergedSheet|r|c`, sheet lower-cased */
  cells: Set<string>;
  /** `baseSheet|row`, sheet lower-cased */
  rowsDeleted: Set<string>;
  rowsKept: Set<string>;
  /** `side|baseSheet|row`: rows a side added that the merge left out, a moved record's copy (moves.ts) */
  rowsDropped: Set<string>;
  colsDeleted: Set<string>;
  colsKept: Set<string>;
  /** base sheet names, lower-cased */
  sheetsDeleted: Set<string>;
  sheetsKept: Set<string>;
  /** a sheet both sides added under one name (lower-cased) -> the side whose sheet a person kept */
  sheetsChosen: Map<string, SideKey>;
  /** lines [from, to) of a base sheet (lower-cased) both sides replaced, and the side whose lines a person dropped */
  replaced: Array<{ axis: 'row' | 'col'; sheet: string; from: number; to: number; loser: SideKey }>;
  count: number;
}

type SideKey = 'main' | 'branch';

const CELL_ADDRESS = /^([A-Z]+)(\d+)$/;

/** The items a person decided to remove (items-merge.ts `breakRemoved`), keyed as the item check keys them. */
function itemsRemovedBy(conflicts: MergeConflict[]): Set<string> {
  const KINDS: Record<string, string> = {
    definedName: 'name',
    dataValidation: 'validation',
    conditionalFormat: 'format',
  };
  const out = new Set<string>();
  for (const conflict of conflicts) {
    if (conflict.resolution !== 'remove') continue;
    const [what, kind, ...key] = conflict.id.split('|');
    if (what === 'removed' && KINDS[kind]) out.add(`${KINDS[kind]}|${key.join('|')}`);
  }
  return out;
}

function decisionsOf(conflicts: MergeConflict[]): Decisions {
  const decisions: Decisions = {
    cells: new Set(),
    rowsDeleted: new Set(),
    rowsKept: new Set(),
    rowsDropped: new Set(),
    colsDeleted: new Set(),
    colsKept: new Set(),
    sheetsDeleted: new Set(),
    sheetsKept: new Set(),
    sheetsChosen: new Map(),
    replaced: [],
    count: 0,
  };
  for (const conflict of conflicts) {
    if (conflict.resolution === undefined) continue;
    decisions.count++;
    // ids are `kind|baseSheet|position` (see conflicts.ts)
    const [, sheet, position] = conflict.id.split('|');
    const kept = conflict.resolution === 'keep';
    switch (conflict.kind) {
      case 'cell': {
        const address = CELL_ADDRESS.exec(conflict.location);
        if (address) {
          const col = lettersToCol(address[1]);
          decisions.cells.add(`${conflict.sheet.toLowerCase()}|${address[2]}|${col}`);
        }
        break;
      }
      case 'row-delete-edit':
        (kept ? decisions.rowsKept : decisions.rowsDeleted).add(
          `${sheet.toLowerCase()}|${position}`,
        );
        break;
      case 'col-delete-edit':
        (kept ? decisions.colsKept : decisions.colsDeleted).add(
          `${sheet.toLowerCase()}|${position}`,
        );
        break;
      case 'row-replace':
      case 'col-replace': {
        const to = Number(conflict.id.split('|')[3]);
        decisions.replaced.push({
          axis: conflict.kind === 'row-replace' ? 'row' : 'col',
          sheet: sheet.toLowerCase(),
          from: Number(position),
          to,
          loser: conflict.resolution === 'branch' ? 'main' : 'branch',
        });
        break;
      }
      case 'row-replace-edit': {
        // `rowaddadd|sheet|mainLine|branchLine|key`: both added the key; the row a decision left out
        if (conflict.id.startsWith('rowaddadd|')) {
          const [, , mainLine, branchLine] = conflict.id.split('|');
          if (conflict.resolution === 'main')
            decisions.rowsDropped.add(`branch|${sheet.toLowerCase()}|${branchLine}`);
          else if (conflict.resolution === 'branch')
            decisions.rowsDropped.add(`main|${sheet.toLowerCase()}|${mainLine}`);
          break;
        }
        // `rowreplaceedit|sheet|from|to|replacedBy`: the replacing side's rows, the edited rows, or both
        const [, , , end, replacedBy] = conflict.id.split('|');
        const from = Number(position);
        const to = Number(end);
        const rows = Array.from(
          { length: to - from },
          (_, i) => `${sheet.toLowerCase()}|${from + i}`,
        );
        if (conflict.resolution === replacedBy)
          for (const row of rows) decisions.rowsDeleted.add(row);
        else {
          for (const row of rows) decisions.rowsKept.add(row);
          // the edited rows alone: the replacing side's new rows went, as decided
          if (conflict.resolution !== 'both')
            decisions.replaced.push({
              axis: 'row',
              sheet: sheet.toLowerCase(),
              from,
              to,
              loser: replacedBy === 'main' ? 'main' : 'branch',
            });
        }
        break;
      }
      case 'sheet-delete-edit':
        (kept ? decisions.sheetsKept : decisions.sheetsDeleted).add(sheet.toLowerCase());
        break;
      case 'sheet-add-add':
        // ids are `addadd|name`; the decision is the side whose sheet is kept
        if (conflict.resolution === 'main' || conflict.resolution === 'branch')
          decisions.sheetsChosen.set(sheet.toLowerCase(), conflict.resolution);
        break;
      default:
        break;
    }
  }
  return decisions;
}

function lookupOf(context: DiffContext): Lookup {
  return (name) => context.transforms.get(name.toLowerCase());
}

function sheetNamed(workbook: WorkbookModel, name: string | undefined): SheetModel | undefined {
  return workbook.sheets.find((sheet) => sheet.name === name);
}

/** `sheet|r|c` with the sheet lower-cased: how cells of the merged file are keyed here. */
function mergedKey(sheet: string, r: number, c: number): string {
  return `${sheet.toLowerCase()}|${r}|${c}`;
}

/**
 * Where each column the draft added under a name Main's table has has its
 * header in the merged file, by merged key, and the name it should hold.
 */
function headersRenamedIn(
  renamed: readonly AddedRename[],
  draftToMerged: DiffContext,
): Map<string, string> {
  const out = new Map<string, string>();
  for (const { table, index, to } of renamed) {
    if (table.headerRows === 0) continue;
    const transform = draftToMerged.transforms.get(table.sheet.toLowerCase());
    const r = transform?.rows.get(table.r1);
    const c = transform?.cols.get(table.c1 + index);
    if (transform?.newName && r && c) out.set(mergedKey(transform.newName, r, c), to);
  }
  return out;
}

/** A sheet diff's rows by position: the old row of each new one, and the old rows deleted. */
interface RowIndex {
  oldOf: Map<number, number>;
  deleted: Set<number>;
}

/** A cell one side changed (or filled), in that side's coordinates, and where it was at the starting point. */
interface ChangedPosition {
  r: number;
  c: number;
  baseRow?: number;
  baseCol?: number;
}

/** The cells whose content a side's sheet diff says must reach the merged file. */
function changedPositions(
  sheetDiff: SheetDiff,
  sideSheet: SheetModel,
  lines: SheetLines,
): ChangedPosition[] {
  const positions: ChangedPosition[] = [];
  if (sheetDiff.status === 'added')
    for (const cell of cellList(sideSheet)) positions.push({ r: cell.r, c: cell.c });
  for (const change of sheetDiff.changes) {
    if (change.type !== 'input' && change.type !== 'formula') continue;
    positions.push({ r: change.newR, c: change.newC, baseRow: change.oldR, baseCol: change.oldC });
  }
  // the cells of each inserted line, from the line index: never a pass over every cell per line
  for (const structural of sheetDiff.structural) {
    const line =
      structural.kind === 'row-inserted'
        ? lines.rows.get(structural.index)
        : structural.kind === 'col-inserted'
          ? lines.cols.get(structural.index)
          : undefined;
    for (const cell of line ?? []) positions.push({ r: cell.r, c: cell.c });
  }
  return positions;
}

export interface SideCheckInput {
  base: WorkbookModel;
  /** the side whose changes are checked */
  side: WorkbookModel;
  /** the other side, whose differences from the merged file those changes must explain */
  other: WorkbookModel;
  merged: WorkbookModel;
  /** how messages name each side */
  sideName: string;
  otherName: string;
  /** which side `side` is */
  sideKey: SideKey;
  /** each side's table and column names as the merged workbook has them (renames.ts) */
  names: {
    side: (formula: string) => string;
    other: (formula: string) => string;
    base: (formula: string) => string;
  };
  /**
   * The header cell, by merged key, of each column the draft added under a
   * name Main's table has, and the name the merge gave it (renames.ts
   * `addedClashes`): the draft's change there arrived when the cell holds it.
   */
  renamedHeaders?: ReadonlyMap<string, string>;
}

/**
 * One direction of the check: every change `side` made relative to base is in
 * the merged file, and every difference between `other` and the merged file is
 * explained by those changes.
 */
/**
 * The diffs a self-check reads, each built once: both directions of the
 * check need the same ones (base to each side, each version to the written
 * file), and the merge has already built base to each side.
 */
class CheckDiffs {
  private readonly contexts = new Map<WorkbookModel, Map<WorkbookModel, DiffContext>>();
  private readonly diffs = new Map<WorkbookModel, Map<WorkbookModel, WorkbookDiff>>();

  constructor(
    known: Array<[from: WorkbookModel, to: WorkbookModel, diff: WorkbookDiff]>,
    layouts: Array<[from: WorkbookModel, to: WorkbookModel, context: DiffContext]> = [],
  ) {
    for (const [from, to, diff] of known) CheckDiffs.once(this.diffs, from, to, () => diff);
    for (const [from, to, context] of layouts)
      CheckDiffs.once(this.contexts, from, to, () => context);
  }

  context(from: WorkbookModel, to: WorkbookModel): DiffContext {
    return CheckDiffs.once(this.contexts, from, to, () => buildDiffContext(from, to));
  }

  private readonly recordContexts = new Map<WorkbookModel, Map<WorkbookModel, DiffContext>>();

  /**
   * `context` with each record the rows moved (a sort, a record moved) mapped to where it went,
   * found here from the two files (moves.ts `sideMoves`), not taken from the merge: a range
   * is read as the records it covers through a sort (the eighteenth review, should 4)
   */
  recordContext(from: WorkbookModel, to: WorkbookModel): DiffContext {
    return CheckDiffs.once(this.recordContexts, from, to, () => {
      const context = this.context(from, to);
      const transforms = new Map(context.transforms);
      for (const [index, alignment] of context.alignments) {
        const sheet = from.sheets[index];
        const pair = context.match.pairs.find((one) => one.a === index);
        const target = pair?.b === null || pair?.b === undefined ? undefined : to.sheets[pair.b];
        const transform = transforms.get(sheet.name.toLowerCase());
        if (!target || !transform) continue;
        const moves = sideMoves(
          sheet,
          target,
          alignment.rows,
          alignment.cols,
          alignment.keys?.movedBy,
        );
        if (!moves.size) continue;
        transforms.set(sheet.name.toLowerCase(), {
          ...transform,
          rows: transform.rows.withRecords(
            new Map([...moves].map(([row, move]) => [row, move.row])),
          ),
        });
      }
      return { ...context, transforms };
    });
  }

  diff(from: WorkbookModel, to: WorkbookModel): WorkbookDiff {
    return CheckDiffs.once(this.diffs, from, to, () =>
      diffWorkbooks(from, to, this.context(from, to)),
    );
  }

  private static once<T>(
    store: Map<WorkbookModel, Map<WorkbookModel, T>>,
    from: WorkbookModel,
    to: WorkbookModel,
    make: () => T,
  ): T {
    const row = store.get(from) ?? new Map<WorkbookModel, T>();
    store.set(from, row);
    const known = row.get(to);
    if (known !== undefined) return known;
    const made = make();
    row.set(to, made);
    return made;
  }
}

class SideCheck {
  /** merged cells holding one of the side's changes */
  private readonly expected = new Set<string>();
  /** merged cells carrying one of the side's formatting changes */
  private readonly formatExpected = new Set<string>();
  /** `mergedSheet|row` of rows kept by a decision */
  private readonly keptRows = new Set<string>();
  /** merged columns a decision kept: the winner's of a replace conflict */
  private readonly keptCols = new Set<string>();
  private readonly baseToSide: WorkbookDiff;
  private readonly baseToOther: WorkbookDiff;
  private readonly otherToMerged: WorkbookDiff;
  private readonly otherToMergedContext: DiffContext;
  private readonly sideToMerged: DiffContext;
  private readonly baseToMerged: DiffContext;
  private readonly baseToOtherContext: DiffContext;
  private readonly baseToSideContext: DiffContext;
  private readonly checkDiffs: CheckDiffs;
  /** each sheet's cells by row and column, built when first asked for */
  private readonly lines = new Map<SheetModel, SheetLines>();
  /** each sheet diff's rows by their old and new positions, built when first asked for */
  private readonly rowIndexes = new Map<SheetDiff, RowIndex>();
  private confirmed = 0;

  constructor(
    private readonly input: SideCheckInput,
    private readonly decisions: Decisions,
    private readonly residue: string[],
    private readonly notes: string[],
    diffs: CheckDiffs,
    /** what the side changed beyond values and structure that the merged file lacks: named, not blocking */
    private readonly notCarried: string[] = [],
  ) {
    const { base, side, other, merged } = input;
    this.checkDiffs = diffs;
    this.baseToSide = diffs.diff(base, side);
    this.sideToMerged = diffs.context(side, merged);
    this.baseToMerged = diffs.context(base, merged);
    this.otherToMerged = diffs.diff(other, merged);
    this.otherToMergedContext = diffs.context(other, merged);
    this.baseToOther = diffs.diff(base, other);
    this.baseToOtherContext = diffs.context(base, other);
    this.baseToSideContext = diffs.context(base, side);
    for (const key of decisions.rowsKept) {
      const [sheet, row] = key.split('|');
      const transform = this.baseToMerged.transforms.get(sheet);
      const mergedRow = transform?.rows.get(Number(row));
      if (transform?.newName && mergedRow)
        this.keptRows.add(`${transform.newName.toLowerCase()}|${mergedRow}`);
    }
    // a replace conflict decided against the other side: the winner's lines of the region,
    // the starting point's that the other side deleted among them, are the decision's
    const otherKey: SideKey = input.sideKey === 'main' ? 'branch' : 'main';
    for (const region of decisions.replaced) {
      if (region.loser !== otherKey) continue;
      const transform = this.baseToMerged.transforms.get(region.sheet);
      if (!transform?.newName) continue;
      const kept = region.axis === 'row' ? this.keptRows : this.keptCols;
      for (let line = region.from; line < region.to; line++) {
        const at = (region.axis === 'row' ? transform.rows : transform.cols).get(line);
        if (at) kept.add(`${transform.newName.toLowerCase()}|${at}`);
      }
    }
  }

  /** Runs both halves; returns how many of the side's changes were found in the merged file. */
  run(): number {
    for (const sheetDiff of this.baseToSide.sheets) this.checkSheetArrived(sheetDiff);
    for (const sheetDiff of this.otherToMerged.sheets) this.checkSheetExplained(sheetDiff);
    // once, from the draft's side: Main is the other side there
    if (this.input.sideKey === 'branch') this.checkRecordRanges();
    return this.confirmed;
  }

  /**
   * Every range formula of the merged file that all three versions hold, each
   * side having moved its ranges by its own rows only, covers every record
   * either side's range covered that the merged file kept, and nothing else
   * (must 1): read through the self-check's own pairing of rows, so a range
   * the merge moved by its ends and left short is named.
   */
  private checkRecordRanges(): void {
    const contexts = [this.baseToMerged, this.sideToMerged, this.otherToMergedContext];
    for (const sheet of this.input.merged.sheets) {
      const moved = contexts.some((context) =>
        [...context.transforms.values()].some(
          (transform) => transform.newName === sheet.name && !transform.rows.isIdentity(),
        ),
      );
      if (!moved) continue;
      for (const cell of Object.values(sheet.cells)) {
        if (!cell.formula?.includes(':')) continue;
        if (this.decisions.cells.has(mergedKey(sheet.name, cell.r, cell.c))) continue;
        const read = this.recordsRead(sheet.name, cell.r, cell.c);
        if (read !== 'missing' && read !== 'extra') continue;
        const label = rowLabel(sheet, cell.r, cell.c);
        this.residue.push(
          `The formula at ${sheet.name}!${toA1(cell.r, cell.c)}${label ? ` (${label})` : ''}, =${cell.formula}, ${read === 'missing' ? 'leaves out a record a side’s version of it covered' : 'covers a record neither side’s version of it covered'}.`,
        );
      }
    }
  }

  /** Every change the side made to one sheet is in the merged file. */
  private checkSheetArrived(sheetDiff: SheetDiff): void {
    const { sideName } = this.input;
    if (sheetDiff.status === 'removed') {
      const oldName = must(sheetDiff.oldName, 'a removed sheet has its old name');
      if (this.decisions.sheetsKept.has(oldName.toLowerCase())) return;
      const transform = this.baseToMerged.transforms.get(oldName.toLowerCase());
      if (transform?.newName)
        this.residue.push(
          `${sideName} deleted the sheet “${oldName}”, but it is still in the merged file.`,
        );
      return;
    }
    const sideSheet = must(
      sheetNamed(this.input.side, sheetDiff.newName),
      'a sheet the side has is in its workbook',
    );
    // a sheet both sides added, where a person kept the other side's
    const chosen = this.decisions.sheetsChosen.get(sideSheet.name.toLowerCase());
    if (sheetDiff.status === 'added' && chosen && chosen !== this.input.sideKey) return;
    const transform = this.sideToMerged.transforms.get(sideSheet.name.toLowerCase());
    if (!transform?.newName) {
      if (sheetDiff.oldName && this.decisions.sheetsDeleted.has(sheetDiff.oldName.toLowerCase()))
        return;
      if (sheetDiff.status === 'unchanged') return;
      this.residue.push(`${sideName}’s sheet “${sideSheet.name}” is missing from the merged file.`);
      return;
    }
    const mergedSheet = must(
      sheetNamed(this.input.merged, transform.newName),
      'a sheet the merged file maps to is in it',
    );
    this.checkFormatsArrived(sheetDiff, sideSheet, mergedSheet, transform);
    this.checkContentArrived(sheetDiff, sideSheet, mergedSheet, transform);
  }

  /**
   * Formatting changes: the merged cell must carry this side's number format
   * and style, unless the other side restyled the same cell too (Main's
   * formatting wins then).
   */
  private checkFormatsArrived(
    sheetDiff: SheetDiff,
    sideSheet: SheetModel,
    mergedSheet: SheetModel,
    transform: SheetTransform,
  ): void {
    const otherDiff = sheetDiff.oldName
      ? this.baseToOther.sheets.find((candidate) => candidate.oldName === sheetDiff.oldName)
      : undefined;
    const otherFormatted = new Set(
      (otherDiff?.changes ?? [])
        .filter((change) => change.type === 'format' || change.formatToo)
        .map((change) => `${change.oldR}|${change.oldC}`),
    );
    for (const change of sheetDiff.changes) {
      if (change.type !== 'format' && !change.formatToo) continue;
      const mergedRow = transform.rows.get(change.newR);
      const mergedCol = transform.cols.get(change.newC);
      if (!mergedRow || !mergedCol) continue;
      const key = mergedKey(mergedSheet.name, mergedRow, mergedCol);
      this.formatExpected.add(key);
      if (otherFormatted.has(`${change.oldR}|${change.oldC}`) || this.decisions.cells.has(key))
        continue;
      if (
        formatsDiffer(
          { sheet: sideSheet, r: change.newR, c: change.newC },
          { sheet: mergedSheet, r: mergedRow, c: mergedCol },
        )
      ) {
        // a format is named where it was not carried, never blocking (round 11): the number
        // format apart, as it is meaning (5% against 0.05)
        const label = change.label ? ` (${change.label})` : '';
        const sideCell = getCell(sideSheet, change.newR, change.newC);
        const mergedCell = getCell(mergedSheet, mergedRow, mergedCol);
        const what =
          (sideCell?.numFmt ?? '') === (mergedCell?.numFmt ?? '') ? 'format' : 'number format';
        this.notCarried.push(
          `${this.input.sideName}’s ${what} for ${sideSheet.name}!${toA1(change.newR, change.newC)}${label} was not carried.`,
        );
        continue;
      }
      if (change.type === 'format') this.confirmed++;
    }
  }

  /** Every value and formula the side changed or added is in the merged file. */
  private checkContentArrived(
    sheetDiff: SheetDiff,
    sideSheet: SheetModel,
    mergedSheet: SheetModel,
    transform: SheetTransform,
  ): void {
    const { sideName } = this.input;
    const baseSheet = (sheetDiff.oldName ?? '').toLowerCase();
    const sideLookup = lookupOf(this.sideToMerged);
    const baseModel = sheetNamed(this.input.base, sheetDiff.oldName);
    for (const position of changedPositions(sheetDiff, sideSheet, this.linesOf(sideSheet))) {
      const mergedRow = transform.rows.get(position.r);
      const mergedCol = transform.cols.get(position.c);
      const sideCell = sideSheet.cells[cellKey(position.r, position.c)];
      // a formula left as the starting point typed it, its rows moved under it by a sort (which
      // Excel does not move references for): the side did not change it (should 2)
      const typed =
        position.baseRow !== undefined && position.baseCol !== undefined
          ? baseModel?.cells[cellKey(position.baseRow, position.baseCol)]?.formula
          : undefined;
      if (typed !== undefined && sideCell?.formula === typed) continue;
      const where = `${sideSheet.name}!${toA1(position.r, position.c)}`;
      // a change to a line of a region both sides replaced, where a person chose the other side's
      if (this.lostToDecision(sheetDiff, baseSheet, position)) continue;
      if (!mergedRow || !mergedCol) {
        // the row or column went, as a person decided
        const { baseRow, baseCol } = position;
        if (baseRow !== undefined && this.decisions.rowsDeleted.has(`${baseSheet}|${baseRow}`))
          continue;
        if (baseCol !== undefined && this.decisions.colsDeleted.has(`${baseSheet}|${baseCol}`))
          continue;
        const side = this.input.sideKey;
        if (!mergedRow && baseRow === undefined && this.dropped(sheetDiff, 'row', position.r, side))
          continue;
        if (!mergedCol && baseCol === undefined && this.dropped(sheetDiff, 'col', position.c, side))
          continue;
        this.residue.push(
          `${sideName}’s change to ${where} (${show(sideCell)}) is missing from the merged file.`,
        );
        continue;
      }
      const key = mergedKey(mergedSheet.name, mergedRow, mergedCol);
      this.expected.add(key);
      if (this.decisions.cells.has(key)) continue;
      const mergedCell = mergedSheet.cells[cellKey(mergedRow, mergedCol)];
      const renamed = this.input.renamedHeaders?.get(key);
      if (renamed !== undefined && !mergedCell?.formula && mergedCell?.value === renamed) {
        this.confirmed++;
        continue;
      }
      if (
        !sameContent(sideCell, sideSheet.name, sideLookup, mergedCell, this.input.names.side) &&
        !this.renameGaveWay(sheetDiff, position, sideCell) &&
        !this.sameSpill(sideSheet, sideCell, mergedSheet, mergedCell, sideLookup) &&
        this.recordsRead(mergedSheet.name, mergedRow, mergedCol) !== 'covered' &&
        !(
          sideCell?.formula &&
          mergedCell?.formula &&
          carriedThroughRun(
            transformFormula(this.input.names.side(sideCell.formula), sideSheet.name, sideLookup),
            mergedCell.formula,
            mergedSheet.name,
            this.pastBase,
          )
        )
      ) {
        const label = rowLabel(sideSheet, position.r, position.c);
        const labelText = label ? ` (${label})` : '';
        this.residue.push(
          `${sideName}’s change to ${where}${labelText} did not arrive: expected ${show(sideCell)}, merged file has ${show(mergedCell)} at ${mergedSheet.name}!${toA1(mergedRow, mergedCol)}.`,
        );
        continue;
      }
      this.confirmed++;
    }
  }

  /**
   * Whether a changed position lies on a line of a replace conflict this side
   * lost: a starting-point line of the region, or one the side put in it.
   */
  private lostToDecision(
    sheetDiff: SheetDiff,
    baseSheet: string,
    position: { r: number; c: number; baseRow?: number; baseCol?: number },
  ): boolean {
    const side = this.input.sideKey;
    if (position.baseRow === undefined && this.dropped(sheetDiff, 'row', position.r, side))
      return true;
    if (position.baseCol === undefined && this.dropped(sheetDiff, 'col', position.c, side))
      return true;
    return this.decisions.replaced.some((region) => {
      if (region.loser !== side || region.sheet !== baseSheet) return false;
      const line = region.axis === 'row' ? position.baseRow : position.baseCol;
      return line !== undefined && line >= region.from && line < region.to;
    });
  }

  /**
   * Whether the merged file's formula at (r, c) is the side's there, which the
   * side left as the starting point typed it while its rows moved under it (a
   * sort, which Excel does not move references for): the merged file reads as
   * the side's file does (should 2).
   */
  private leftAsTyped(sheetName: string, r: number, c: number): boolean {
    const formula = sheetNamed(this.input.merged, sheetName)?.cells[cellKey(r, c)]?.formula;
    if (formula === undefined) return false;
    const at = (workbook: WorkbookModel, context: DiffContext): string | undefined => {
      for (const [name, transform] of context.transforms) {
        if (transform.newName !== sheetName) continue;
        const row = originOf(transform.rows, r);
        const col = originOf(transform.cols, c);
        if (row === undefined || col === undefined) return undefined;
        return workbook.sheets.find((one) => one.name.toLowerCase() === name)?.cells[
          cellKey(row, col)
        ]?.formula;
      }
      return undefined;
    };
    return (
      at(this.input.side, this.sideToMerged) === formula &&
      at(this.input.base, this.baseToMerged) === formula
    );
  }

  /** Rows a check of ranges as records may still read (range-records.ts), over the whole check. */
  private readonly recordBudget = { left: 20_000_000 };

  /**
   * The merged file's formula at (r, c) read as records (range-records.ts):
   * `covered` when it is the one formula of all three versions, each side's
   * ranges moved by its own rows, covering every record either side's covered
   * and nothing else; read independently of how the merge moved it.
   */
  private recordsRead(sheetName: string, r: number, c: number): RecordsRead {
    const mergedSheet = sheetNamed(this.input.merged, sheetName);
    const formula = mergedSheet?.cells[cellKey(r, c)]?.formula;
    if (!formula?.includes(':')) return 'unrelated';
    const version = (
      workbook: WorkbookModel,
      context: DiffContext,
      names: (f: string) => string,
    ) => {
      for (const [name, transform] of context.transforms) {
        if (transform.newName !== sheetName) continue;
        const sheet = workbook.sheets.find((one) => one.name.toLowerCase() === name);
        const row = originOf(transform.rows, r);
        const col = originOf(transform.cols, c);
        if (!sheet || row === undefined || col === undefined) return undefined;
        const cell = sheet.cells[cellKey(row, col)];
        if (!cell?.formula) return undefined;
        return {
          formula: names(cell.formula),
          sheet: sheet.name,
          toMerged: lookupOf(context),
          lastRow: (one: string) =>
            workbook.sheets.find((s) => s.name.toLowerCase() === one.toLowerCase())?.rowCount,
        };
      }
      return undefined;
    };
    const { base, side, other, names, merged } = this.input;
    const versions = {
      base: version(base, this.checkDiffs.recordContext(base, merged), names.base),
      side: version(side, this.checkDiffs.recordContext(side, merged), names.side),
      other: version(other, this.checkDiffs.recordContext(other, merged), names.other),
    };
    if (!versions.base || !versions.side || !versions.other) return 'unrelated';
    return recordsCovered(
      { formula, sheet: sheetName },
      { base: versions.base, side: versions.side, other: versions.other },
      this.recordBudget,
    );
  }

  /** A difference between the other side and the merged file must be one of the side's changes or a decision. */
  private explain(sheet: string, r: number, c: number, what: string): void {
    const key = mergedKey(sheet, r, c);
    if (this.expected.has(key) || this.decisions.cells.has(key)) return;
    if (this.recordsRead(sheet, r, c) === 'covered') return;
    if (this.leftAsTyped(sheet, r, c)) return;
    if (this.input.renamedHeaders?.has(key)) return;
    if (this.keptRows.has(`${sheet.toLowerCase()}|${r}`)) return;
    if (this.keptCols.has(`${sheet.toLowerCase()}|${c}`)) return;
    this.residue.push(
      `Unexplained difference from ${this.input.otherName} at ${sheet}!${toA1(r, c)}: ${what}.`,
    );
  }

  /** Everything that differs between the other side and the merged file is one of the side's changes. */
  private checkSheetExplained(sheetDiff: SheetDiff): void {
    const { otherName } = this.input;
    const mergedSheet = sheetNamed(this.input.merged, sheetDiff.newName);
    if (sheetDiff.status === 'removed') {
      const baseName = this.baseToOther.sheets.find(
        (candidate) => candidate.newName === sheetDiff.oldName,
      )?.oldName;
      const deletedBySide = baseName
        ? this.baseToSide.sheets.some(
            (candidate) => candidate.oldName === baseName && candidate.status === 'removed',
          )
        : false;
      const deletedByDecision =
        (!!baseName && this.decisions.sheetsDeleted.has(baseName.toLowerCase())) ||
        // the other side's added sheet, where a person kept this side's of that name
        (!baseName &&
          this.decisions.sheetsChosen.get((sheetDiff.oldName ?? '').toLowerCase()) ===
            this.input.sideKey);
      if (!deletedBySide && !deletedByDecision)
        this.residue.push(
          `${otherName}’s sheet “${sheetDiff.oldName}” disappeared from the merged file.`,
        );
      return;
    }
    if (!mergedSheet) return;
    if (sheetDiff.status === 'added') {
      // a starting point's sheet the other side deleted and a person kept (it keeps its name): the
      // side's changes to it are checked as arrived, and the rest is the starting point's
      const kept = [...this.decisions.sheetsKept].some(
        (name) =>
          name === mergedSheet.name.toLowerCase() ||
          this.baseToMerged.transforms.get(name)?.newName === mergedSheet.name,
      );
      if (kept) return;
      for (const cell of cellList(mergedSheet))
        this.explain(mergedSheet.name, cell.r, cell.c, `new sheet content ${show(cell)}`);
      return;
    }
    for (const change of sheetDiff.changes) {
      if (change.type !== 'input' && change.type !== 'formula') continue;
      if (change.type === 'formula' && this.movedOnly(sheetDiff, change)) continue;
      if (change.type === 'formula' && this.renamedOnly(sheetDiff, change)) continue;
      if (change.type === 'formula' && this.carriedOnly(sheetDiff, change)) continue;
      if (this.spilledOnly(sheetDiff, change)) continue;
      this.explain(
        mergedSheet.name,
        change.newR,
        change.newC,
        `${show(change.after)} instead of ${show(change.before)}`,
      );
    }
    for (const change of sheetDiff.changes) {
      if (change.type !== 'format') continue;
      const key = mergedKey(mergedSheet.name, change.newR, change.newC);
      if (this.formatExpected.has(key) || this.expected.has(key) || this.decisions.cells.has(key))
        continue;
      this.notes.push(
        `Formatting at ${mergedSheet.name}!${toA1(change.newR, change.newC)} differs from ${otherName} although neither side changed it.`,
      );
    }
    const moved = this.movedByDecision(sheetDiff, mergedSheet);
    for (const entry of sheetDiff.rows) {
      if (entry.status === 'inserted' && entry.new && moved.to.has(entry.new)) continue;
      if (entry.status === 'deleted' && entry.old && moved.from.has(entry.old)) continue;
      if (entry.status === 'inserted' && entry.new) {
        for (const cell of this.linesOf(mergedSheet).rows.get(entry.new) ?? []) {
          this.explain(
            mergedSheet.name,
            cell.r,
            cell.c,
            `a row that ${otherName} does not have (${show(cell)})`,
          );
        }
      }
      if (entry.status === 'deleted' && entry.old) this.checkRowGone(sheetDiff, entry.old);
    }
  }

  /**
   * Whether the side's change to a formula is only its own table or column
   * rename (Excel's, through every formula), at a cell the other side edited:
   * the other side's formula is taken, the rename carried into it, and the
   * other direction of the check finds that edit arrived.
   */
  private renameGaveWay(
    sheetDiff: SheetDiff,
    position: ChangedPosition,
    sideCell: CellModel | undefined,
  ): boolean {
    const { baseRow, baseCol } = position;
    const is = sideCell?.formula;
    const baseSheet = sheetNamed(this.input.base, sheetDiff.oldName);
    if (!is || !baseSheet || baseRow === undefined || baseCol === undefined) return false;
    const was = baseSheet.cells[cellKey(baseRow, baseCol)]?.formula;
    if (!was) return false;
    const { names } = this.input;
    if (names.base(was) === was && names.side(is) === is) return false;
    const renamedOnly = onlyMoved(
      names.base(was),
      baseSheet.name,
      lookupOf(this.baseToSideContext),
      names.side(is),
    );
    if (!renamedOnly) return false;
    const there = this.baseToOtherContext.transforms.get(baseSheet.name.toLowerCase());
    const otherRow = there?.rows.get(baseRow);
    const otherCol = there?.cols.get(baseCol);
    const otherSheet = sheetNamed(this.input.other, there?.newName ?? undefined);
    if (!otherSheet || !otherRow || !otherCol) return false;
    const theirs = otherSheet.cells[cellKey(otherRow, otherCol)];
    // the other side edited it: not its formula moved and renamed only
    return !(
      theirs?.formula &&
      onlyMoved(
        names.base(was),
        baseSheet.name,
        lookupOf(this.baseToOtherContext),
        names.other(theirs.formula),
      )
    );
  }

  /**
   * Whether a formula differs from the other side's only by a table or a
   * column this side renamed, carried into it (renames.ts).
   */
  /** Each sheet's cells an array formula spills into, with the formula's cell (align.ts). */
  private readonly spills = new Map<SheetModel, Map<CellModel, CellModel>>();

  private spilledFrom(sheet: SheetModel, cell: CellModel | undefined): CellModel | undefined {
    if (!cell || cell.formula) return undefined;
    let spilled = this.spills.get(sheet);
    if (!spilled) {
      spilled = spilledCells(cellList(sheet));
      this.spills.set(sheet, spilled);
    }
    return spilled.get(cell);
  }

  /**
   * Whether two cells an array formula spills into are the same: the same
   * place in an array. Their values are its output, compared no more than a
   * formula's value is; the array's formula is checked at its own cell.
   */
  private sameSpill(
    sideSheet: SheetModel,
    sideCell: CellModel | undefined,
    mergedSheet: SheetModel,
    mergedCell: CellModel | undefined,
    lookup: Lookup,
  ): boolean {
    const a = this.spilledFrom(sideSheet, sideCell);
    const b = this.spilledFrom(mergedSheet, mergedCell);
    if (!a || !b || !sideCell || !mergedCell) return false;
    return sameArrayPlace(a, sideCell, b, mergedCell, lookup(sideSheet.name));
  }

  /** Whether the other side's cell and the merged one are the same spilled place of the same array. */
  private spilledOnly(sheetDiff: SheetDiff, change: CellChange): boolean {
    const otherSheet = sheetNamed(this.input.other, sheetDiff.oldName);
    const mergedSheet = sheetNamed(this.input.merged, sheetDiff.newName);
    if (!otherSheet || !mergedSheet) return false;
    const a = this.spilledFrom(otherSheet, otherSheet.cells[cellKey(change.oldR, change.oldC)]);
    const b = this.spilledFrom(mergedSheet, mergedSheet.cells[cellKey(change.newR, change.newC)]);
    const at = { r: change.oldR, c: change.oldC };
    const to = { r: change.newR, c: change.newC };
    if (!a || !b) return false;
    return sameArrayPlace(a, at, b, to, lookupOf(this.otherToMergedContext)(otherSheet.name));
  }

  /** The starting point's last row and column in each merged sheet. */
  private readonly pastBase: PastBase = (mergedSheet) => {
    for (const sheet of this.input.base.sheets) {
      const transform = lookupOf(this.baseToMerged)(sheet.name);
      if (transform?.newName?.toLowerCase() !== mergedSheet) continue;
      return {
        rows: transform.rows.rangeEnd(1, Math.max(1, sheet.rowCount)) ?? 0,
        cols: transform.cols.rangeEnd(1, Math.max(1, sheet.colCount)) ?? 0,
      };
    }
    return undefined;
  };

  /** Whether the other side's formula differs from the merged one only by a range carried through the added lines. */
  private carriedOnly(sheetDiff: SheetDiff, change: CellChange): boolean {
    const before = change.before?.formula;
    const after = change.after?.formula;
    if (!before || !after || !sheetDiff.oldName || !sheetDiff.newName) return false;
    const moved = transformFormula(
      this.input.names.other(before),
      sheetDiff.oldName,
      lookupOf(this.otherToMergedContext),
    );
    return carriedThroughRun(moved, after, sheetDiff.newName, this.pastBase);
  }

  private renamedOnly(sheetDiff: SheetDiff, change: CellChange): boolean {
    const before = change.before?.formula;
    const after = change.after?.formula;
    if (!before || !after || !sheetDiff.oldName) return false;
    const renamed = this.input.names.other(before);
    if (renamed === before) return false;
    return onlyMoved(renamed, sheetDiff.oldName, lookupOf(this.otherToMergedContext), after);
  }

  /**
   * Whether a formula differs from the other side's only because the merge
   * kept a line that side deleted: the other side has the starting point's
   * formula moved by its own row and column changes, and the merged file has
   * the starting point's formula moved into place. Neither side edited it.
   */
  private movedOnly(sheetDiff: SheetDiff, change: CellChange): boolean {
    const baseDiff = this.baseToOther.sheets.find(
      (candidate) => candidate.newName === sheetDiff.oldName,
    );
    const otherSheet = sheetNamed(this.input.other, sheetDiff.oldName);
    const mergedSheet = sheetNamed(this.input.merged, sheetDiff.newName);
    if (!baseDiff?.oldName || !otherSheet || !mergedSheet) return false;
    const baseSheet = sheetNamed(this.input.base, baseDiff.oldName);
    const baseRow = this.rowIndex(baseDiff).oldOf.get(change.oldR);
    const baseCol = baseDiff.cols.find((entry) => entry.new === change.oldC)?.old;
    if (!baseSheet || !baseRow || !baseCol) return false;
    const was = baseSheet.cells[cellKey(baseRow, baseCol)]?.formula;
    const theirs = otherSheet.cells[cellKey(change.oldR, change.oldC)]?.formula;
    const merged = mergedSheet.cells[cellKey(change.newR, change.newC)]?.formula;
    if (was === undefined || theirs === undefined || merged === undefined) return false;
    return (
      onlyMoved(was, baseSheet.name, lookupOf(this.baseToOtherContext), theirs) &&
      onlyMoved(was, baseSheet.name, lookupOf(this.baseToMerged), merged)
    );
  }

  /**
   * Whether `line`, which `loser` inserted (`sheetDiff` is from the starting
   * point to that side), was dropped by a person's decision of a replace conflict.
   */
  private dropped(
    sheetDiff: SheetDiff,
    axis: 'row' | 'col',
    line: number,
    loser: SideKey,
  ): boolean {
    const sheet = (sheetDiff.oldName ?? '').toLowerCase();
    // a moved record's copy the merge left out (moves.ts)
    if (axis === 'row' && this.decisions.rowsDropped.has(`${loser}|${sheet}|${line}`)) return true;
    const regions = this.decisions.replaced.filter(
      (region) => region.axis === axis && region.sheet === sheet && region.loser === loser,
    );
    if (!regions.length) return false;
    // the starting point's lines kept around it, nearest first
    let before = 0;
    let after = Infinity;
    for (const entry of axis === 'row' ? sheetDiff.rows : sheetDiff.cols) {
      if (!entry.new || !entry.old) continue;
      if (entry.new < line) before = Math.max(before, entry.old);
      if (entry.new > line) after = Math.min(after, entry.old);
    }
    // inserted at a gap of the region: between the side's kept lines around it, which may lie inside it
    return regions.some((region) => before < region.to && after >= region.from);
  }

  private rowIndex(sheetDiff: SheetDiff): RowIndex {
    let index = this.rowIndexes.get(sheetDiff);
    if (!index) {
      index = { oldOf: new Map(), deleted: new Set() };
      for (const entry of sheetDiff.rows) {
        if (entry.new && entry.old) index.oldOf.set(entry.new, entry.old);
        if (entry.old && entry.new === null) index.deleted.add(entry.old);
      }
      this.rowIndexes.set(sheetDiff, index);
    }
    return index;
  }

  private linesOf(sheet: SheetModel): SheetLines {
    let lines = this.lines.get(sheet);
    if (!lines) {
      lines = linesOf(sheet);
      this.lines.set(sheet, lines);
    }
    return lines;
  }

  /** A row of the other side that is not in the merged file must have been deleted by the side or a decision. */
  /**
   * On a sheet where the merge decided records' moves (rows it left out or
   * kept, moves.ts), the other side's rows the merged file holds whole at
   * another row: moved, not gone and new. Elsewhere a row moved is still
   * checked as gone and new, so an order undone unasked is caught.
   */
  private movedByDecision(
    sheetDiff: SheetDiff,
    mergedSheet: SheetModel,
  ): { from: Set<number>; to: Set<number> } {
    const none = { from: new Set<number>(), to: new Set<number>() };
    const baseName = this.baseToOther.sheets
      .find((candidate) => candidate.newName === sheetDiff.oldName)
      ?.oldName?.toLowerCase();
    if (!baseName) return none;
    const decided =
      [...this.decisions.rowsDropped].some((key) => key.split('|')[1] === baseName) ||
      [...this.decisions.rowsKept].some((key) => key.split('|')[0] === baseName);
    if (!decided) return none;
    const otherIndex = this.input.other.sheets.findIndex(
      (sheet) => sheet.name === sheetDiff.oldName,
    );
    const alignment = this.otherToMergedContext.alignments.get(otherIndex);
    if (!alignment) return none;
    const moves = movedRows(
      this.input.other.sheets[otherIndex],
      mergedSheet,
      alignment.rows,
      alignment.cols,
    );
    return { from: new Set(moves.keys()), to: new Set(moves.values()) };
  }

  private checkRowGone(sheetDiff: SheetDiff, otherRow: number): void {
    const { sideName, otherName } = this.input;
    const otherSheet = must(
      sheetNamed(this.input.other, sheetDiff.oldName),
      'a sheet the other side has is in its workbook',
    );
    if (!this.linesOf(otherSheet).rows.has(otherRow)) return;
    const baseDiff = this.baseToOther.sheets.find(
      (candidate) => candidate.newName === sheetDiff.oldName,
    );
    const baseRow = baseDiff && this.rowIndex(baseDiff).oldOf.get(otherRow);
    const baseName = baseDiff?.oldName;
    const otherKey: SideKey = this.input.sideKey === 'main' ? 'branch' : 'main';
    if (!baseRow && baseDiff && this.dropped(baseDiff, 'row', otherRow, otherKey)) return;
    if (!baseRow || !baseName) {
      this.residue.push(
        `${otherName}’s new row ${otherRow} on “${sheetDiff.oldName}” (${rowLabel(otherSheet, otherRow) ?? ''}) is missing from the merged file.`,
      );
      return;
    }
    const sideDiff = this.baseToSide.sheets.find((candidate) => candidate.oldName === baseName);
    const deletedBySide = !!sideDiff && this.rowIndex(sideDiff).deleted.has(baseRow);
    if (deletedBySide || this.decisions.rowsDeleted.has(`${baseName.toLowerCase()}|${baseRow}`))
      return;
    this.residue.push(
      `Row ${otherRow} on “${sheetDiff.oldName}” (${rowLabel(otherSheet, otherRow) ?? 'no label'}) disappeared although ${sideName} did not delete it.`,
    );
  }
}

/**
 * Check a written merge `merged` of `main` and `draft` (from `base`) in both
 * directions. `known` takes the merge's own diffs from base to each side,
 * which are then not built again.
 */
/** The self-check: it reads every version and changes none, so each sheet's cells are listed once. */
export function selfCheckXlsx(...args: Parameters<typeof selfCheckOnce>): SelfCheckResult {
  return listingCells(() => selfCheckOnce(...args));
}

function selfCheckOnce(
  base: WorkbookModel,
  main: WorkbookModel,
  draft: WorkbookModel,
  merged: WorkbookModel,
  conflicts: MergeConflict[],
  known: {
    baseToMain?: WorkbookDiff;
    baseToDraft?: WorkbookDiff;
    /** the merge's alignments of base with Main and with the draft */
    contexts?: { main: DiffContext; branch: DiffContext };
    plan?: MergePlan;
    /** rows (`baseSheet|row`, lower-cased) deleted as a decided option said, unasked */
    rowsDeleted?: string[];
    /** rows a side added that moves left out (`side|baseSheet|row`) */
    rowsDropped?: string[];
    /** rows of the starting point a side deleted that moves kept (`baseSheet|row`) */
    rowsKept?: string[];
  } = {},
): SelfCheckResult {
  const residue: string[] = [];
  const notes: string[] = [];
  const notCarried: string[] = [];
  const decisions = decisionsOf(conflicts);
  for (const row of known.rowsDeleted ?? []) decisions.rowsDeleted.add(row);
  for (const row of known.rowsDropped ?? []) decisions.rowsDropped.add(row);
  for (const row of known.rowsKept ?? []) decisions.rowsKept.add(row);
  const seeded: Array<[WorkbookModel, WorkbookModel, WorkbookDiff]> = [];
  if (known.baseToMain) seeded.push([base, main, known.baseToMain]);
  if (known.baseToDraft) seeded.push([base, draft, known.baseToDraft]);
  // where each side's rows and columns landed, as planned (plan-layout.ts says why that is safe)
  const layouts: Array<[WorkbookModel, WorkbookModel, DiffContext]> = [];
  if (known.contexts)
    layouts.push([base, main, known.contexts.main], [base, draft, known.contexts.branch]);
  if (known.plan)
    for (const [from, side] of [
      [base, 'base'],
      [main, 'main'],
      [draft, 'branch'],
    ] as const) {
      const layout = planLayout(known.plan, side, from, merged);
      if (layout) layouts.push([from, merged, layout]);
    }
  const diffs = new CheckDiffs(seeded, layouts);
  // a table or a column one side renamed is named so in the other side's formulas (renames.ts)
  // a column of Main's and one of the draft's in one place of the merged file are one column
  const inMerged = (side: WorkbookModel, sheet: string, column: number): string | undefined => {
    const transform = diffs.context(side, merged).transforms.get(sheet.toLowerCase());
    if (!transform) return `${sheet.toLowerCase()}\u0000${column}`;
    const at = transform.cols.get(column);
    return at === null || !transform.newName
      ? undefined
      : `${transform.newName.toLowerCase()}\u0000${at}`;
  };
  const naming = tableNaming(
    { base: base.tables, main: main.tables, branch: draft.tables },
    { main: diffs.context(base, main).transforms, branch: diffs.context(base, draft).transforms },
    (mainSheet, mainColumn, draftSheet, draftColumn) => {
      const one = inMerged(main, mainSheet, mainColumn);
      return one !== undefined && one === inMerged(draft, draftSheet, draftColumn);
    },
  );
  const renamedHeaders = headersRenamedIn(naming.addedRenamed, diffs.context(draft, merged));
  const fromDraft = new SideCheck(
    {
      base,
      side: draft,
      other: main,
      merged,
      sideName: 'The draft',
      otherName: 'Main',
      sideKey: 'branch',
      names: { side: naming.rewrite.branch, other: naming.rewrite.main, base: naming.rewrite.base },
      renamedHeaders,
    },
    decisions,
    residue,
    notes,
    diffs,
    notCarried,
  ).run();
  const fromMain = new SideCheck(
    {
      base,
      side: main,
      other: draft,
      merged,
      sideName: 'Main',
      otherName: 'the draft',
      sideKey: 'main',
      names: { side: naming.rewrite.main, other: naming.rewrite.branch, base: naming.rewrite.base },
      renamedHeaders,
    },
    decisions,
    residue,
    notes,
    diffs,
    notCarried,
  ).run();
  // names, notes, rules and hidden sheets, each held to the three-way rule; each version's
  // ranges moved as the records they cover, records moved by a sort included, found here from the
  // files: a name, a format or a validation that leaves out a record a side's covered is residue
  const layoutOf = (from: WorkbookModel) => {
    const { transforms } = diffs.recordContext(from, merged);
    return (name: string) => transforms.get(name.toLowerCase());
  };
  const items = checkItems({
    base,
    main,
    draft,
    merged,
    layouts: { base: layoutOf(base), main: layoutOf(main), draft: layoutOf(draft) },
    rename: { base: naming.rewrite.base, main: naming.rewrite.main, draft: naming.rewrite.branch },
    broken: {
      main: (formula) => withTablesBroken(formula, naming.removedFor.main),
      draft: (formula) => withTablesBroken(formula, naming.removedFor.branch),
    },
    removedByDecision: itemsRemovedBy(conflicts),
  });
  residue.push(...items.residue);
  notes.push(...items.notes);
  // each record found by its key, without the merge's pairing of rows (record-check.ts)
  residue.push(...checkRecordsByKey(base, main, draft, merged, conflicts));
  residue.push(...faultResidue(merged.faults ?? [], 'Excel'));
  // no reference past Excel's last row or column (the round-18 census, F12)
  residue.push(...gridResidue(base, merged));
  // what the packages hold beyond the models, three ways: named where a side's is not in the merged file
  notCarried.push(...packagePlaces(diffs, { base, main, draft, merged }));
  const wayThrough = merged.faults?.length ? merged.wayThrough : undefined;
  return {
    ...(wayThrough ? { wayThrough } : {}),
    ok: residue.length === 0,
    confirmed: {
      fromMain: fromMain + items.fromMain,
      fromDraft: fromDraft + items.fromDraft,
      decisions: decisions.count,
    },
    residue: [...new Set(residue)],
    notes: notes.length ? [...new Set(notes)] : undefined,
    ...(notCarried.length
      ? {
          notCarried: boundedNotCarried(
            notCarried,
            merged.sheets.map((sheet) => sheet.name),
          ),
          notCarriedCount: notCarriedTotal(notCarried),
        }
      : {}),
  };
}

/** Whether a difference is said at `place` for `one` of its columns, rows or cells (or for all of it). */
const has = (map: Map<string, Set<string>>, place: string, one: string): boolean => {
  const at = map.get(place);
  return !!at && (at.has(one) || at.has(''));
};

/** The most sentences the not-carried list holds; past it, one more says how many there are in all. */
export const MAX_NOT_CARRIED = 40;
/** The most columns, rows or cells (or runs of them) a sentence lists; past it, how many more. */
const MAX_LISTED = 12;
/** The most sheets a sentence said for many names; past it, how many more. */
const MAX_SHEETS_LISTED = 3;
/** The longest a sentence is written, whatever its place's name holds. */
const MAX_SENTENCE = 1000;

/** `items` listed, the first `most` by name and the rest as a count: "A, B and 3 more". */
function listed(items: string[], most: number, more = 'more'): string {
  if (items.length <= 1) return items.join('');
  if (items.length <= most) return `${items.slice(0, -1).join(', ')} and ${items.at(-1)}`;
  return `${items.slice(0, most).join(', ')} and ${items.length - most} ${more}`;
}

/** Columns or rows as runs of consecutive ones (A:XFD, 1:1048576); cells, or a mix, as they are. */
function runsOf(ones: string[]): string[] {
  const columns = ones.every((one) => /^[A-Z]+$/.test(one));
  const rows = !columns && ones.every((one) => /^\d+$/.test(one));
  if (!columns && !rows) return ones;
  const indexes = [
    ...new Set(ones.map((one) => (columns ? lettersToCol(one) : Number(one)))),
  ].toSorted((a, b) => a - b);
  const name = (index: number): string => (columns ? colToLetters(index) : String(index));
  const runs: string[] = [];
  for (let i = 0; i < indexes.length;) {
    let j = i;
    while (j + 1 < indexes.length && indexes[j + 1] === indexes[j] + 1) j++;
    runs.push(j === i ? name(indexes[i]) : `${name(indexes[i])}:${name(indexes[j])}`);
    i = j + 1;
  }
  return runs;
}

/** A place with the columns, rows or cells meant there, consecutive ones as ranges, at most `MAX_LISTED`. */
const placeWith = (place: string, ones: string[]): string =>
  ones.length && ones[0]
    ? `${place} (${listed(runsOf(ones), MAX_LISTED).replace(/ and (?=\S+$)/, ', ')})`
    : place;

/**
 * The not-carried list with a fixed ceiling on its size: the same sentence
 * on several sheets said once for them all, at most `MAX_NOT_CARRIED`
 * sentences, none longer than `MAX_SENTENCE`, every one a real one: how
 * many there are in all is `notCarriedCount` beside it (the platform
 * track's decision; a sentence may name one thing on several sheets, so the
 * total less the sentences is not how many more).
 */
export function boundedNotCarried(sentences: string[], sheetNames: Iterable<string>): string[] {
  return notCarriedSaid(sentences, sheetNames).slice(0, MAX_NOT_CARRIED);
}

/** How many separate things were not carried: each sentence once, before one thing on several sheets is said once. */
export function notCarriedTotal(sentences: string[]): number {
  return new Set(sentences).size;
}

/** Each sentence not carried as the list says it: once for every sheet it is on, and clipped. */
function notCarriedSaid(sentences: string[], sheetNames: Iterable<string>): string[] {
  const sheets = new Set(sheetNames);
  const groups = new Map<string, { sentence: string; sheets: string[] }>();
  for (const sentence of new Set(sentences)) {
    const quoted = [...sentence.matchAll(/“([^”]*)”/g)].filter(([, name]) => sheets.has(name));
    const only = quoted.length === 1 ? quoted[0] : undefined;
    const key =
      only?.index === undefined
        ? sentence
        : `${sentence.slice(0, only.index)}\u0000${sentence.slice(only.index + only[0].length)}`;
    const group = groups.get(key);
    if (group && only) group.sheets.push(only[0]);
    else groups.set(key, { sentence, sheets: only ? [only[0]] : [] });
  }
  const said = [...groups].map(([key, { sentence, sheets: names }]) =>
    names.length > 1
      ? key.replace(
          '\u0000',
          names.length <= MAX_SHEETS_LISTED
            ? listed(names, MAX_SHEETS_LISTED)
            : listed(names, MAX_SHEETS_LISTED, 'more sheets'),
        )
      : sentence,
  );
  return said.map((sentence) =>
    sentence.length > MAX_SENTENCE ? `${sentence.slice(0, MAX_SENTENCE - 1)}…` : sentence,
  );
}

/**
 * A place as the comparison names it, the same whichever way it is read:
 * less the cells it lists there (they differ from pair to pair) and less
 * "added" or "removed" (base to the draft adds what the draft to the merged
 * file removes).
 */
const placeOf = (phrase: string): string =>
  phrase.replace(/” \([^()]*\)$/, '”').replace(/ (?:added|removed)( on “[^”]*”)?$/, '$1');

/** The comparison's phrase for parts beyond the cells: compared by the tally's keys instead. */
const PARTS_PHRASE = /^parts beyond the cells: /;

/**
 * A note's box (a VML drawing), which the writers write afresh from the
 * notes (unmodelled.ts `MODELLED_PART`): the note is compared as itself.
 */
const WRITTEN_AFRESH_PHRASE = /\bxl\/drawings\/[^\s]*\.vml\b/i;

/**
 * The values of formulas recalculated every time (NOW, RAND, INDIRECT and the
 * like): Excel works them out when the file opens, which every written file
 * asks for, so a side's value is no change to carry, as the diff says.
 */
const VOLATILE_PHRASE = /^values of formulas recalculated every time\b/;

/**
 * A sheet's filter, held to the three-way rule by the item check
 * (items-check.ts) with every version's range moved by the records it
 * covers: read two versions at a time, a record one side added past the
 * other's filter looks like the filter not carried (the twentieth review,
 * r02 case A), so it is left to that check.
 */
const FILTER_PHRASE = /^the filter on “/;

/** Who a sentence is about. */
export type NotCarriedSide = 'main' | 'draft';

/**
 * What a sentence says of a place: the side's change was not carried (the
 * merged file has the other's); a place on a sheet the side added is not
 * there; the merged file's is not the side's though neither changed it; or
 * it is neither side's.
 */
export type NotCarriedWhat = 'change' | 'added-sheet' | 'unchanged' | 'neither';

/** A place's article: "the page setup", but "something else" and "where …" stand alone. */
const withArticle = (place: string): string => {
  const bare = place.replace(/^the /, '');
  return /^(something|where|links?|parts?) /.test(bare) ? bare : `the ${bare}`;
};

const capitalised = (text: string): string => text.charAt(0).toUpperCase() + text.slice(1);

/**
 * Every sentence the self-check says of a place not carried, built from the
 * place (bare, as the comparison names it), the side and what happened:
 * one function, so the side's name, its case and the article are right in
 * every kind (the web track's eighth look, must B).
 */
export function notCarriedSentence(
  place: string,
  side: NotCarriedSide,
  what: NotCarriedWhat,
): string {
  const own = side === 'draft' ? 'the draft’s' : 'Main’s';
  const other = side === 'draft' ? 'Main’s' : 'the draft’s';
  const who = side === 'draft' ? 'the draft' : 'Main';
  const thing = withArticle(place);
  switch (what) {
    case 'change':
      return `${capitalised(own)} change to ${thing} was not carried: the merged file has ${other}.`;
    case 'added-sheet':
      return `On a sheet ${who} added, ${thing} is not in the merged file.`;
    case 'unchanged':
      return `In the merged file, ${thing} is not ${own}, though neither side changed it.`;
    case 'neither':
      return `In the merged file, ${thing} is neither Main’s nor the draft’s.`;
  }
}

/** A name as compared: Excel names tables and columns without regard to case. */
const lower = (text: string) => text.toLowerCase();

/**
 * Whether the merged file's table `name` holds the columns the merge owes
 * it, by what they are rather than how its part writes them (the twelfth
 * review, should 7): the starting point's columns that neither side deleted,
 * each named as the side that renamed it named it, and the columns each side
 * added, a draft's whose name Main's has named as Excel names a second one
 * (`Note2`), as many as its range is wide.
 */
function tableColumnsExplained(
  name: string,
  versions: {
    base: WorkbookModel;
    main: WorkbookModel;
    draft: WorkbookModel;
    merged: WorkbookModel;
  },
): boolean {
  const merged = versions.merged.tables?.find((one) => lower(one.name) === lower(name));
  // each version's table: by the id Excel keeps through a rename, else by the name (the
  // fourteenth review, should 1: a table one side renamed, its columns renamed on the other)
  const find = (model: WorkbookModel) =>
    (merged?.id !== undefined
      ? model.tables?.find(
          (one) => one.id === merged.id && lower(one.sheet) === lower(merged.sheet),
        )
      : undefined) ?? model.tables?.find((one) => lower(one.name) === lower(name));
  const [base, main, draft] = [find(versions.base), find(versions.main), find(versions.draft)];
  if (!base?.columns || !main?.columns || !draft?.columns || !merged?.columns) return false;
  // the table's name three ways: the side that renamed it named it
  const owedName = lower(main.name) !== lower(base.name) ? main.name : draft.name;
  if (lower(owedName) !== lower(merged.name)) return false;
  if (merged.c2 - merged.c1 + 1 !== merged.columns.length) return false;
  // a side's column for a starting point's one: by its id, else by its name
  const counterpart = (side: typeof base, i: number): string | null => {
    const id = base.columnIds?.[i];
    const at =
      id !== undefined && side.columnIds?.length
        ? side.columnIds.indexOf(id)
        : (side.columns ?? []).findIndex(
            (column) => lower(column) === lower(base.columns?.[i] ?? ''),
          );
    return at < 0 ? null : (side.columns?.[at] ?? null);
  };
  const isBase = (side: typeof base, i: number): boolean => {
    const id = side.columnIds?.[i];
    return id !== undefined && base.columnIds?.length
      ? base.columnIds.includes(id)
      : base.columns?.some((column) => lower(column) === lower(side.columns?.[i] ?? '')) === true;
  };
  const owed: string[] = [];
  base.columns.forEach((was, i) => {
    const [ours, theirs] = [counterpart(main, i), counterpart(draft, i)];
    if (ours === null || theirs === null) return;
    owed.push(lower(ours) !== lower(was) ? ours : theirs);
  });
  const addedBy = (side: typeof base) => (side.columns ?? []).filter((_, i) => !isBase(side, i));
  owed.push(...addedBy(main));
  const taken = new Set(owed.map(lower));
  for (const column of addedBy(draft)) {
    let named = column;
    for (let n = 2; taken.has(lower(named)); n++) named = `${column}${n}`;
    taken.add(lower(named));
    owed.push(named);
  }
  const sorted = (list: string[]) => list.map(lower).toSorted().join('\u0000');
  return sorted(owed) === sorted(merged.columns);
}

/** A column (C), row (5) or cell (C5) of a place moved by `transform`; null where it went. */
function movedPlace(one: string, transform: SheetTransform | undefined): string | null {
  if (!one || !transform) return one;
  const cell = /^([A-Z]+)(\d+)$/.exec(one);
  if (cell) {
    const [r, c] = [transform.rows.get(Number(cell[2])), transform.cols.get(lettersToCol(cell[1]))];
    return r === null || c === null ? null : toA1(r, c);
  }
  if (/^\d+$/.test(one)) {
    const r = transform.rows.get(Number(one));
    return r === null ? null : String(r);
  }
  if (/^[A-Z]+$/.test(one)) {
    const c = transform.cols.get(lettersToCol(one));
    return c === null ? null : colToLetters(c);
  }
  return one;
}

/**
 * The three-way rule over what the packages hold beyond the models (the
 * comparison's `alsoDifferent`, round 11): where the merged file is not a
 * side's, it must be the other side's because that side changed it; and it
 * is one side's or the other's, never a third. A place breaking it is named
 * (`notCarriedSentence`), unless the writer named it already (the merged
 * file's `unmerged`). Every side's places are read in the merged file's
 * layout, its sheet names and its rows and columns where the merge put them,
 * so rows moved are not a difference (eleventh review, should 1); parts are
 * compared by the tally's keys. These are formatting and parts beyond the
 * cells: named, never blocking; values and structure the side checks hold.
 */
function packagePlaces(
  diffs: CheckDiffs,
  sides: { base: WorkbookModel; main: WorkbookModel; draft: WorkbookModel; merged: WorkbookModel },
): string[] {
  const { base, main, draft, merged } = sides;
  /** `from`'s places in the merged file's layout */
  const intoMerged = (
    from: WorkbookModel,
    places: Map<string, Set<string>>,
  ): Map<string, Set<string>> => {
    if (from === merged) return places;
    const context = diffs.context(from, merged);
    const names = new Map<string, string>();
    for (const pair of context.match.pairs)
      if (pair.a !== null && pair.b !== null)
        names.set(from.sheets[pair.a].name, merged.sheets[pair.b].name);
    const out = new Map<string, Set<string>>();
    for (const [place, ones] of places) {
      let sheet: string | undefined;
      const named = place.replace(/“([^”]*)”/g, (quoted, name: string) => {
        const to = names.get(name);
        if (to === undefined) return quoted;
        sheet ??= name;
        return `“${to}”`;
      });
      const transform =
        sheet === undefined ? undefined : context.transforms.get(sheet.toLowerCase());
      const at = out.get(named) ?? new Set<string>();
      for (const one of ones) {
        const moved = movedPlace(one, transform);
        if (moved !== null) at.add(moved);
      }
      if (at.size) out.set(named, at);
    }
    return out;
  };
  // each difference as its place and, where the phrase lists them, one column, row or cell there
  const said = (from: WorkbookModel, to: WorkbookModel): Map<string, Set<string>> => {
    const diff = diffs.diff(from, to);
    const out = new Map<string, Set<string>>();
    for (const phrase of diff.alsoDifferent ?? []) {
      if (
        PARTS_PHRASE.test(phrase) ||
        WRITTEN_AFRESH_PHRASE.test(phrase) ||
        VOLATILE_PHRASE.test(phrase) ||
        FILTER_PHRASE.test(phrase)
      )
        continue;
      const place = placeOf(phrase);
      const at = out.get(place) ?? new Set<string>();
      for (const one of placesListed(diff, phrase) ?? ['']) at.add(one);
      out.set(place, at);
    }
    for (const key of from.parts && to.parts ? partsDiffering(from.parts, to.parts) : [])
      out.set(partPlace(key), new Set(['']));
    return intoMerged(to, out);
  };
  const changed = { main: said(base, main), draft: said(base, draft) };
  const left = { main: said(main, merged), draft: said(draft, merged) };
  const named = (merged.unmerged ?? []).join('\n').toLowerCase();
  const unnamed = (place: string): boolean => !named.includes(place.toLowerCase());
  // the sheets each side added: what is on them is that side's change
  const baseSheets = new Set(base.sheets.map((sheet) => sheet.name.toLowerCase()));
  const addedBy = (model: WorkbookModel, place: string): boolean =>
    [...place.matchAll(/“([^”]*)”/g)].some(
      ([, name]) =>
        !baseSheets.has(name.toLowerCase()) &&
        model.sheets.some((sheet) => sheet.name.toLowerCase() === name.toLowerCase()),
    );
  const out: string[] = [];
  for (const [side, other, model] of [
    ['draft', 'main', draft],
    ['main', 'draft', main],
  ] as const)
    for (const [place, ones] of left[side]) {
      if (!unnamed(place)) continue;
      const lost = [...ones].filter(
        (one) => !has(left[other], place, one) && !has(changed[other], place, one),
      );
      if (!lost.length) continue;
      if (addedBy(model, place)) {
        out.push(notCarriedSentence(placeWith(place, lost), side, 'added-sheet'));
        continue;
      }
      // a change the side made, or what the side kept as it was that the writer did not keep
      const made = lost.filter((one) => has(changed[side], place, one));
      const kept = lost.filter((one) => !has(changed[side], place, one));
      if (made.length) out.push(notCarriedSentence(placeWith(place, made), side, 'change'));
      if (kept.length) out.push(notCarriedSentence(placeWith(place, kept), side, 'unchanged'));
    }
  for (const [place, ones] of left.main) {
    if (!unnamed(place)) continue;
    // a table both sides changed the columns of, holding each side's: the merge's, by design
    const table = /Excel table “([^”]*)”/.exec(place)?.[1];
    if (table !== undefined && tableColumnsExplained(table, sides)) continue;
    const third = [...ones].filter((one) => has(left.draft, place, one));
    if (third.length) out.push(notCarriedSentence(placeWith(place, third), 'main', 'neither'));
  }
  return out;
}
