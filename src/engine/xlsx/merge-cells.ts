/**
 * The cell-level part of a workbook merge, once the plan has fixed every
 * sheet's rows and columns. Each cell of the result is compared on the three
 * sides in merged coordinates: formulas are rewritten for every structural
 * change on both sides first, so a reference that only shifted is not a
 * change. One side changed it: take that side. Both changed it the same way:
 * take it. Both changed it differently: a conflict.
 */
import { typedText, type ConflictLog } from '../common/conflicts';
import { must } from '../common/must';
import { formatSignature } from './classify';
import { cellConflict, danglingReferenceConflict, deletedNameConflict } from './conflicts';
import { FormulaReader } from './reads';
import { namedIn, withTablesBroken, type TableNaming } from './renames';
import {
  AxisMap,
  canonicalFormula,
  onlyMoved,
  runReads,
  sameFormula,
  transformFormula,
  type SheetTransform,
} from './formula';
import { recordRangesDetailed, type InDoubt, type RecordRanges } from './range-records';
import { colLabel, joinLabels, rowLabel } from './labels';
import { spilledCells } from './align';
import {
  axisMapFromOrigins,
  mergedIndex,
  sourceSheetName,
  type Origin,
  type PlanSheet,
  type Side,
  type SourceSide,
  type StyleSource,
} from './plan';
import {
  cellKey,
  isEmptyCell,
  type CellModel,
  type Pos,
  type CellValue,
  type SheetModel,
  type WorkbookModel,
} from './types';
import { formatValue, parseUserInput, sameConstant, typedFormat, valueToString } from './values';
import { heldAsStored } from './held';
import { InvalidEditError } from '../common/errors';
import type { MergeConflict } from '../types';
import { parseRange, quoteSheetName, toA1 } from './a1';
import { sameRuns, type RichRun } from './rich-text';

/** How many cells came from each side; the merge adds its row counts to the same record. */
export interface CellMergeCounts {
  fromMain: number;
  fromBranch: number;
  /** cells both sides changed the same way */
  both: number;
}

/** Cells (merged coordinates) whose content each side changed, for interaction warnings. */
export interface ChangedCells {
  main: Pos[];
  branch: Pos[];
  /**
   * Formulas held at Excel's stored value (held.ts: a link to another
   * workbook, a reference to its own cell) the merge took from the side that
   * changed that value, refreshing or re-pointing it: the value is that side's
   * Excel's, and what the cell feeds is computed from it (recalc.ts heldTaken).
   */
  held?: Pos[];
}

export type MergeSources = Record<SourceSide, WorkbookModel>;

/** What a cell holds, in merged coordinates, for comparing the three sides. */
type Content =
  | { kind: 'empty' }
  | { kind: 'formula'; formula: string }
  | { kind: 'value'; value: CellValue; runs?: RichRun[] };

function sameContent(x: Content, y: Content): boolean {
  if (x.kind === 'empty') return y.kind === 'empty';
  if (x.kind === 'formula') return y.kind === 'formula' && x.formula === y.formula;
  // two constants: the same number only, and the same rich text runs
  return y.kind === 'value' && sameConstant(x.value, y.value) && sameRuns(x.runs, y.runs);
}

type Lookup = (sheetName: string) => SheetTransform | undefined;

/** What a person typed to resolve a conflict at `where`; a date it could be two ways is refused. */
function typedChoice(typed: string, where: string): ReturnType<typeof parseUserInput> {
  const parsed = parseUserInput(typed);
  if (parsed.refused)
    throw new InvalidEditError(`The value typed for ${where}: ${parsed.refused}.`);
  return parsed;
}

/** One side of the merge: its workbook, and how its sheets map into the merged workbook. */
interface SideView {
  workbook: WorkbookModel;
  lookup: Lookup;
  /** the side's table and column names as the merged workbook has them (renames.ts) */
  names: (formula: string) => string;
}

/** Each sheet of `side` -> its place in the merged workbook (or nowhere). */
function transformsInto(
  planSheets: PlanSheet[],
  side: SourceSide,
  workbook: WorkbookModel,
): Lookup {
  const transforms = new Map<string, SheetTransform>();
  for (const planSheet of planSheets) {
    const sourceName = sourceSheetName(planSheet, side);
    if (!sourceName) continue;
    const source = must(
      workbook.sheets.find((sheet) => sheet.name === sourceName),
      `the plan's ${side} sheet “${sourceName}” exists`,
    );
    transforms.set(sourceName.toLowerCase(), {
      newName: planSheet.name,
      rows: axisMapFromOrigins(planSheet.rows, side, source.rowCount),
      cols: axisMapFromOrigins(planSheet.cols, side, source.colCount),
    });
  }
  // sheets of this side that are not in the result
  for (const sheet of workbook.sheets) {
    if (transforms.has(sheet.name.toLowerCase())) continue;
    transforms.set(sheet.name.toLowerCase(), {
      newName: null,
      rows: AxisMap.identity(),
      cols: AxisMap.identity(),
    });
  }
  return (name) => transforms.get(name.toLowerCase());
}

/**
 * A sheet's column widths and merged ranges moved through `rows` and `cols`
 * (old position to new): a width goes with its column, a merge keeps the
 * lines of it that survive; one all of whose rows or columns are gone goes.
 */
function movedLayout(
  sheet: Pick<SheetModel, 'colWidths' | 'merges'>,
  rows: AxisMap,
  cols: AxisMap,
): Pick<SheetModel, 'colWidths' | 'merges'> {
  const out: Pick<SheetModel, 'colWidths' | 'merges'> = {};
  if (sheet.colWidths) {
    const widths: Record<number, number> = {};
    for (const [col, width] of Object.entries(sheet.colWidths)) {
      const there = cols.get(Number(col));
      if (there !== null) widths[there] = width;
    }
    out.colWidths = widths;
  }
  const merges: string[] = [];
  for (const merge of sheet.merges ?? []) {
    const { r1, c1, r2, c2 } = parseRange(merge);
    const top = rows.rangeStart(r1, r2);
    const bottom = rows.rangeEnd(r1, r2);
    const left = cols.rangeStart(c1, c2);
    const right = cols.rangeEnd(c1, c2);
    if (top === null || bottom === null || left === null || right === null) continue;
    if (top === bottom && left === right) continue;
    merges.push(`${toA1(top, left)}:${toA1(bottom, right)}`);
  }
  if (merges.length) out.merges = merges;
  return out;
}

/** A cell on one side, where it sits there. */
interface SideCell {
  sheet: SheetModel;
  r: number;
  c: number;
  cell: CellModel | undefined;
}

/** The cell at the row and column origins on `side`, if that side has both and the sheet. */
function sideCell(
  sheet: SheetModel | undefined,
  side: SourceSide,
  row: Origin,
  col: Origin,
): SideCell | undefined {
  const r = row[side];
  const c = col[side];
  if (r === undefined || c === undefined || !sheet) return undefined;
  return { sheet, r, c, cell: sheet.cells[cellKey(r, c)] };
}

/**
 * The merged positions where at least one side holds a cell, as 0-based row
 * and column indexes in reading order. A sheet reaching its far corner has
 * 17 billion positions and few cells, so the merge visits only these.
 */
function occupiedPositions(
  planSheet: PlanSheet,
  sheets: Partial<Record<SourceSide, SheetModel>>,
): Array<[number, number]> {
  const width = planSheet.cols.length;
  const keys = new Set<number>();
  for (const side of ['base', 'main', 'branch'] as const) {
    const sheet = sheets[side];
    if (!sheet) continue;
    const rows = mergedIndex(planSheet.rows, side);
    const cols = mergedIndex(planSheet.cols, side);
    for (const cell of Object.values(sheet.cells)) {
      const r = cell.r < rows.length ? rows[cell.r] : 0;
      const c = cell.c < cols.length ? cols[cell.c] : 0;
      if (r && c) keys.add((r - 1) * width + (c - 1));
    }
  }
  const ordered = [...keys];
  ordered.sort((x, y) => x - y);
  return ordered.map((key) => [Math.floor(key / width), key % width]);
}

/**
 * Whether `one`'s formula is already #REF! and `other`'s is not, when both
 * come out the same in the merged sheet: `one` deleted what it read, and its
 * own copy is taken, so the break is that side's change and not the merge's.
 */
function brokenOnlyIn(one: SideCell, other: SideCell): boolean {
  return (
    (one.cell?.formula ?? '').includes('#REF!') && !(other.cell?.formula ?? '').includes('#REF!')
  );
}

const unchanged = (formula: string) => formula;

/** A workbook's defined names, lower-cased. */
function namesOf(workbook: WorkbookModel): Set<string> {
  return new Set((workbook.names ?? []).map((name) => name.name.toLowerCase()));
}

/** Merges the cells of every planned sheet. Fills each plan sheet's `styleFrom` on the way. */
/** A side as a question names it. */
const sideWho = (side: Side): string => (side === 'main' ? 'Main' : 'the draft');

/** The text with its first letter a capital. */
const capitalFirst = (text: string): string => text.charAt(0).toUpperCase() + text.slice(1);

class CellMerger {
  private readonly sides: Record<SourceSide, SideView>;

  constructor(
    private readonly planSheets: PlanSheet[],
    sources: MergeSources,
    private readonly log: ConflictLog,
    private readonly counts: CellMergeCounts,
    private readonly changedBy: ChangedCells,
    /** each side's own row, column and sheet changes, from the starting point's sheet names */
    private readonly fromBase?: Record<Side, Map<string, SheetTransform>>,
    private readonly naming?: TableNaming,
    /** where the sentences naming the formulas read through added lines go (should 3) */
    private readonly notices?: string[],
  ) {
    const names = naming?.rewrite;
    this.sides = {
      main: {
        workbook: sources.main,
        lookup: transformsInto(planSheets, 'main', sources.main),
        names: names?.main ?? unchanged,
      },
      branch: {
        workbook: sources.branch,
        lookup: transformsInto(planSheets, 'branch', sources.branch),
        names: names?.branch ?? unchanged,
      },
      base: {
        workbook: sources.base,
        lookup: transformsInto(planSheets, 'base', sources.base),
        names: names?.base ?? unchanged,
      },
    };
  }

  /** per side, lazily: what its formulas read, and the defined names the other side deleted */
  private readonly readers = new Map<Side, FormulaReader>();
  private deletedBy?: Record<Side, Set<string>>;

  /** The defined names (lower-cased) each side deleted: the starting point's that side no longer has. */
  private deleted(side: Side): Set<string> {
    if (!this.deletedBy) {
      const base = namesOf(this.sides.base.workbook);
      const gone = (workbook: WorkbookModel) => {
        const kept = namesOf(workbook);
        return new Set([...base].filter((name) => !kept.has(name)));
      };
      this.deletedBy = {
        main: gone(this.sides.main.workbook),
        branch: gone(this.sides.branch.workbook),
      };
    }
    return this.deletedBy[side];
  }

  /** The names a side's formula uses (through other names too), lower-cased. */
  private namesUsed(side: Side, sheetName: string, cell: CellModel): ReadonlySet<string> {
    let reader = this.readers.get(side);
    if (!reader) {
      reader = new FormulaReader(this.sides[side].workbook);
      this.readers.set(side, reader);
    }
    return reader.read(sheetName, cell.formula ?? '', cell)?.names ?? new Set();
  }

  /**
   * A formula a side added or edited that uses a defined name the other side
   * deleted would break (#NAME?), and one naming a table Main removed (#REF!):
   * a conflict naming the formula and the name, decided as a dangling
   * reference is. A name the starting point's formula at the place used
   * already is no new use.
   */
  private checkNames(
    merged: CellModel | undefined,
    source: SideCell,
    side: Side,
    planSheet: PlanSheet,
    base?: SideCell,
  ): CellModel | undefined {
    const formula = source.cell?.formula;
    if (!merged || !formula || !source.cell) return merged;
    const deleted = this.deleted(side === 'main' ? 'branch' : 'main');
    const removed = this.naming?.removedFor[side];
    if (!deleted.size && !removed?.size) return merged;
    const baseTables = base?.cell?.formula ? namedIn(base.cell.formula) : undefined;
    const table = removed?.size
      ? [...namedIn(formula)].find(([used]) => removed.has(used) && !baseTables?.has(used))?.[1]
      : undefined;
    const before =
      base?.cell?.formula && this.sides.base.workbook.names?.length
        ? new FormulaReader(this.sides.base.workbook).read(
            base.sheet.name,
            base.cell.formula,
            base.cell,
          )?.names
        : undefined;
    const name = deleted.size
      ? [...this.namesUsed(side, source.sheet.name, source.cell)].find(
          (used) => deleted.has(used) && !before?.has(used),
        )
      : undefined;
    if (!name && !table) return merged;
    const shown = name
      ? (this.sides[side].workbook.names?.find((one) => one.name.toLowerCase() === name)?.name ??
        name)
      : (table ?? '');
    // a reference to a table or a column that is gone is #REF! in the file, as Excel writes one: never a file it repairs
    const broken =
      table && merged.formula && removed
        ? { ...merged, formula: withTablesBroken(merged.formula, removed) }
        : merged;
    return this.decideBroken(
      deletedNameConflict({
        side,
        sheetName: planSheet.name,
        r: merged.r,
        c: merged.c,
        source: source.cell,
        sourceSheetName: source.sheet.name,
        label: rowLabel(source.sheet, source.cell.r, source.cell.c),
        name: shown,
        table: !name,
      }),
      broken,
      planSheet,
    );
  }

  /** A side's formula in the merged workbook: its references moved, its tables named as merged. */
  private into(formula: string, side: SourceSide, sheetName: string): string {
    const view = this.sides[side];
    return view.names(transformFormula(formula, sheetName, view.lookup));
  }

  /** Formulas whose ranges met the lines added past the end: carried through them, or ending before them. */
  private readonly runFormulas = {
    carried: [] as string[],
    before: [] as string[],
    followed: [] as string[],
  };

  sheets(): SheetModel[] {
    const sheets = this.planSheets.map((planSheet) => this.mergeSheet(planSheet));
    // an array formula a typed value blocks: Excel shows #SPILL!, so its value is not current
    const blockedNames: string[] = [];
    for (const sheet of sheets)
      for (const { r, c, at } of this.blockedSpills.get(sheet.name) ?? []) {
        const key = cellKey(r, c);
        const anchor = sheet.cells[key];
        if (!anchor?.formula || anchor.stale) continue;
        sheet.cells[key] = { ...anchor, stale: true };
        blockedNames.push(`${quoteSheetName(sheet.name)}!${toA1(r, c)} (by ${at})`);
      }
    if (blockedNames.length)
      this.notices?.push(
        `${blockedNames.length === 1 ? 'A formula whose results fill' : `${blockedNames.length} formulas whose results fill`} the cells beside ${blockedNames.length === 1 ? 'it has' : 'them have'} a value typed in ${blockedNames.length === 1 ? 'its' : 'their'} way, so Excel shows #SPILL! there; ${blockedNames.length === 1 ? 'it is' : 'they are'} not recalculated: ${blockedNames.join(', ')}.`,
      );
    const { carried, before, followed } = this.runFormulas;
    if (followed.length)
      this.notices?.push(
        `${followed.length === 1 ? 'A formula' : `${followed.length} formulas`} pointing at a record that was moved ${followed.length === 1 ? 'points' : 'point'} at it where it went, with any edit to ${followed.length === 1 ? 'the formula' : 'them'}: ${named(followed)}.`,
      );
    if (carried.length)
      this.notices?.push(
        `${carried.length === 1 ? 'A formula' : `${carried.length} formulas`} reading through a record added past the end of the data now ${carried.length === 1 ? 'reads' : 'read'} through the last record both sides added: ${named(carried)}.`,
      );
    if (before.length)
      this.notices?.push(
        `${before.length === 1 ? 'A formula' : `${before.length} formulas`} ending just before the records added past the end of the data ${before.length === 1 ? 'reads' : 'read'} none of them and ${before.length === 1 ? 'is' : 'are'} left as written: ${named(before)}.`,
      );
    return sheets;
  }

  private sheetOf(side: SourceSide, name: string | undefined): SheetModel | undefined {
    if (!name) return undefined;
    return this.sides[side].workbook.sheets.find((sheet) => sheet.name === name);
  }

  /** Each sheet's cells an array formula spills into, with the formula's cell (align.ts). */
  private readonly spills = new Map<SheetModel, Map<CellModel, CellModel>>();

  private spilledFrom(side: SourceSide, sheetName: string, cell: CellModel): CellModel | undefined {
    const sheet = this.sides[side].workbook.sheets.find((one) => one.name === sheetName);
    if (!sheet) return undefined;
    let spilled = this.spills.get(sheet);
    if (!spilled) {
      spilled = spilledCells(Object.values(sheet.cells));
      this.spills.set(sheet, spilled);
    }
    return spilled.get(cell);
  }

  /**
   * The anchor of the array formula whose results a side blocked by typing a
   * value in their way: the cell holds a constant where the starting point's
   * array spilled, and the side's anchor, the same formula, holds Excel's
   * #SPILL! (an output a changed input recomputed leaves the anchor's value a
   * result). Undefined otherwise.
   */
  private typedInSpill(side: Side, cell: SideCell, base: SideCell): CellModel | undefined {
    if (!cell.cell || cell.cell.formula || isEmptyCell(cell.cell)) return undefined;
    if (!base.cell || base.cell.formula) return undefined;
    const baseAnchor = this.spilledFrom('base', base.sheet.name, base.cell);
    if (!baseAnchor?.formula || isSpillError(baseAnchor.value)) return undefined;
    const r = cell.cell.r - (base.cell.r - baseAnchor.r);
    const c = cell.cell.c - (base.cell.c - baseAnchor.c);
    const anchor = cell.sheet.cells[cellKey(r, c)];
    if (!anchor?.formula || !isSpillError(anchor.value)) return undefined;
    const formula = canonicalFormula(this.into(anchor.formula, side, cell.sheet.name));
    const was = canonicalFormula(this.into(baseAnchor.formula, 'base', base.sheet.name));
    return formula === was ? anchor : undefined;
  }

  /** Array formulas a value typed in their spill range blocks, by merged sheet: their positions there. */
  private readonly blockedSpills = new Map<string, Array<{ r: number; c: number; at: string }>>();

  private contentOf(cell: CellModel | undefined, side: SourceSide, sheetName: string): Content {
    if (!cell || isEmptyCell(cell)) return { kind: 'empty' };
    // a cell an array spills into holds its output: the side changed it only by changing the array
    const from = !cell.formula ? this.spilledFrom(side, sheetName, cell) : undefined;
    if (from?.formula)
      return {
        kind: 'formula',
        formula: `{${cell.r - from.r},${cell.c - from.c}}${canonicalFormula(this.into(from.formula, side, sheetName))}`,
      };
    if (!cell.formula) return { kind: 'value', value: cell.value, runs: cell.runs };
    const formula = canonicalFormula(this.into(cell.formula, side, sheetName));
    // a formula held at Excel's stored value (a link to another workbook, a reference to its own
    // cell): the value is what a side changes, refreshing or re-pointing the link (the twenty-first
    // review, must 2: the draft's refreshed 20 was written back as Main's 10)
    if (heldAsStored(cell, sheetName))
      return { kind: 'formula', formula: `${formula}\u0000${valueToString(cell.value)}` };
    return { kind: 'formula', formula };
  }

  /** The cell as it goes into the result at (r, c), its formula rewritten into merged coordinates. */
  private materialise(
    cell: CellModel | undefined,
    side: SourceSide,
    sheetName: string,
    r: number,
    c: number,
  ): CellModel | undefined {
    if (!cell || isEmptyCell(cell)) return undefined;
    const out: CellModel = {
      r,
      c,
      value: cell.value,
      numFmt: cell.numFmt,
      styleKey: cell.styleKey,
    };
    if (cell.runs && !cell.formula) out.runs = cell.runs;
    if (cell.formula) out.formula = this.into(cell.formula, side, sheetName);
    // an array formula stays one, over its range moved into the merged file's positions
    if (cell.array) {
      out.array = true;
      const spill = cell.spill && transformFormula(cell.spill, sheetName, this.sides[side].lookup);
      if (spill && !spill.includes('#REF!')) out.spill = spill.replace(/\$/g, '');
    }
    out.text = formatValue(out.value, out.numFmt);
    return out;
  }

  /**
   * A formula taken from one side that points at a row, column or sheet the
   * other side deleted ends up as #REF!. Report it instead of silently
   * breaking it, unless the formula was broken on that side already.
   */
  private checkDangling(
    merged: CellModel | undefined,
    source: SideCell,
    side: Side,
    planSheet: PlanSheet,
  ): CellModel | undefined {
    if (!merged?.formula?.includes('#REF!')) return merged;
    if ((source.cell?.formula ?? '').includes('#REF!')) return merged;
    const sourceCell = must(source.cell, 'a merged formula has a source cell');
    const conflict = danglingReferenceConflict({
      side,
      sheetName: planSheet.name,
      r: merged.r,
      c: merged.c,
      source: sourceCell,
      sourceSheetName: source.sheet.name,
      label: rowLabel(source.sheet, sourceCell.r, sourceCell.c),
    });
    return this.decideBroken(conflict, merged, planSheet);
  }

  /** A formula that would break, decided: kept as merged, cleared, or a typed value in its place. */
  private decideBroken(
    conflict: MergeConflict,
    merged: CellModel,
    planSheet: PlanSheet,
  ): CellModel | undefined {
    const choice = this.log.decide(conflict, 'accept');
    if (choice === 'clear') return undefined;
    const typed = typedText(choice);
    if (typed === undefined) return merged;
    const parsed = typedChoice(typed, `${planSheet.name}!${toA1(merged.r, merged.c)}`);
    const numFmt = typedFormat(parsed.value, merged.numFmt, parsed.format);
    return {
      ...merged,
      formula: parsed.formula,
      value: parsed.value,
      numFmt,
      text: formatValue(parsed.value, numFmt),
    };
  }

  private mergeSheet(planSheet: PlanSheet): SheetModel {
    const cells: Record<string, CellModel> = {};
    const base = this.sheetOf('base', planSheet.baseName);
    const main = this.sheetOf('main', planSheet.mainName);
    const branch = this.sheetOf('branch', planSheet.branchName);
    // positions no side holds a cell at stay empty; their formatting is the writers' business
    for (const [rowIndex, colIndex] of occupiedPositions(planSheet, { base, main, branch })) {
      const row = planSheet.rows[rowIndex];
      const col = planSheet.cols[colIndex];
      const r = rowIndex + 1;
      const c = colIndex + 1;
      const mainCell = sideCell(main, 'main', row, col);
      const branchCell = sideCell(branch, 'branch', row, col);
      const baseCell = sideCell(base, 'base', row, col);
      const at = { planSheet, cells, r, c };
      if (baseCell && mainCell && branchCell)
        this.mergeThreeWay(at, baseCell, mainCell, branchCell);
      else if (baseCell && mainCell) this.takeSide(at, 'main', mainCell, baseCell);
      else if (baseCell && branchCell) this.takeSide(at, 'branch', branchCell, baseCell);
      else if (mainCell && branchCell) this.mergeAdded(at, row, mainCell, branchCell);
      else if (mainCell) {
        if (mainCell.cell && row.base === undefined)
          this.changedBy.main.push({ sheet: planSheet.name, r, c });
        this.takeSide(at, 'main', mainCell);
      } else if (branchCell) {
        if (branchCell.cell && row.base === undefined)
          this.changedBy.branch.push({ sheet: planSheet.name, r, c });
        this.takeSide(at, 'branch', branchCell);
      }
    }
    let rowCount = 0;
    let colCount = 0;
    for (const cell of Object.values(cells)) {
      rowCount = Math.max(rowCount, cell.r);
      colCount = Math.max(colCount, cell.c);
    }
    const template = must(main ?? branch, 'every merged sheet comes from Main or the draft');
    // the column widths and merged ranges the writer keeps: Main's (the draft's for its own sheet), moved
    const from: SourceSide = main ? 'main' : 'branch';
    const layout = movedLayout(
      template,
      axisMapFromOrigins(planSheet.rows, from, template.rowCount),
      axisMapFromOrigins(planSheet.cols, from, template.colCount),
    );
    return { name: planSheet.name, hidden: template.hidden, rowCount, colCount, cells, ...layout };
  }

  /**
   * A line both sides added (past the end, merge-axis.ts `appendedLines`):
   * the union of their cells. A cell only one side wrote is that side's; one
   * both wrote alike is taken once; one both wrote differently is a conflict.
   */
  private mergeAdded(at: CellTarget, row: Origin, main: SideCell, branch: SideCell): void {
    const position: Pos = { sheet: at.planSheet.name, r: at.r, c: at.c };
    const mainContent = this.contentOf(main.cell, 'main', main.sheet.name);
    const branchContent = this.contentOf(branch.cell, 'branch', branch.sheet.name);
    if (branchContent.kind === 'empty' || sameContent(mainContent, branchContent)) {
      if (mainContent.kind !== 'empty' && row.base === undefined)
        this.changedBy.main.push(position);
      if (mainContent.kind !== 'empty' && branchContent.kind !== 'empty') this.counts.both++;
      this.takeSide(at, 'main', main);
      return;
    }
    if (mainContent.kind === 'empty') {
      if (row.base === undefined) this.changedBy.branch.push(position);
      this.takeSide(at, 'branch', branch);
      return;
    }
    // no starting point's cell: the conflict's starting point is empty
    const base: SideCell = { sheet: main.sheet, r: main.r, c: main.c, cell: undefined };
    const decided = this.decideCell(at, base, main, branch);
    if (decided !== 'done') this.takeSide(at, decided, decided === 'main' ? main : branch);
  }

  /** Take the cell from one side as it is, content and style. */
  private takeSide(at: CellTarget, side: Side, source: SideCell, base?: SideCell): void {
    const merged = this.checkNames(
      this.checkDangling(
        this.materialise(source.cell, side, source.sheet.name, at.r, at.c),
        source,
        side,
        at.planSheet,
      ),
      source,
      side,
      at.planSheet,
      base,
    );
    const key = cellKey(at.r, at.c);
    if (merged) at.cells[key] = merged;
    at.planSheet.styleFrom[key] = styleSource(side, source);
    if (merged) this.noteRun(at, side, source, merged);
  }

  /**
   * Names a formula taken from `side` whose ranges met the lines added past
   * the end: moved again under a fresh count (runReads), so only its own
   * ranges count, not those of the copies compared before it was chosen.
   */
  private noteRun(at: CellTarget, side: SourceSide, source: SideCell, merged: CellModel): void {
    if (!source.cell?.formula || !merged.formula) return;
    const { carried, before, followed } = runReads;
    runReads.own = { r: at.r, c: at.c };
    try {
      this.into(source.cell.formula, side, source.sheet.name);
    } finally {
      runReads.own = undefined;
    }
    const name = `${quoteSheetName(at.planSheet.name)}!${toA1(at.r, at.c)} (=${merged.formula})`;
    if (runReads.followed > followed) this.runFormulas.followed.push(name);
    if (runReads.carried === carried && runReads.before === before) return;
    this.runFormulas[runReads.carried > carried ? 'carried' : 'before'].push(name);
  }

  /**
   * Whether a side's formula is the starting point's moved by that side's own
   * row, column and sheet changes: SUM(B2:B4) on a side that deleted row 2 is
   * SUM(B2:B3) there, and is no edit of it. Seen in the merged sheet's
   * coordinates it differs from the starting point's when the merge keeps a
   * row that side deleted, so it is compared where the side has it.
   */
  private movedOnly(base: SideCell, side: Side, source: SideCell): boolean {
    const was = base.cell?.formula;
    const is = source.cell?.formula;
    if (was === undefined || is === undefined || !this.fromBase) return false;
    const transforms = this.fromBase[side];
    return onlyMoved(was, base.sheet.name, (name) => transforms.get(name.toLowerCase()), is);
  }

  /**
   * The formula in the merged file when all three versions hold it in one
   * shape and each side moved its ranges only by its own rows (deleting,
   * inserting, moving, sorting): each range covering every record any
   * version's covers (range-records.ts). Undefined otherwise.
   */
  private recordRanges(base: SideCell, main: SideCell, branch: SideCell): RecordRanges | undefined {
    const [was, mine, theirs] = [base.cell?.formula, main.cell?.formula, branch.cell?.formula];
    if (!this.fromBase || was === undefined || mine === undefined || theirs === undefined)
      return undefined;
    if (!was.includes(':')) return undefined;
    const fromBase = this.fromBase;
    const from = (side: Side) => (name: string) => fromBase[side].get(name.toLowerCase());
    return recordRangesDetailed({
      base: { formula: was, sheet: base.sheet.name },
      main: { formula: mine, sheet: main.sheet.name },
      branch: { formula: theirs, sheet: branch.sheet.name },
      fromBase: { main: from('main'), branch: from('branch') },
      toMerged: {
        base: this.sides.base.lookup,
        main: this.sides.main.lookup,
        branch: this.sides.branch.lookup,
      },
    });
  }

  /** All three sides have the cell: take the side that changed it, or ask. */
  private mergeThreeWay(at: CellTarget, base: SideCell, main: SideCell, branch: SideCell): void {
    const baseContent = this.contentOf(base.cell, 'base', base.sheet.name);
    let mainContent = this.contentOf(main.cell, 'main', main.sheet.name);
    let branchContent = this.contentOf(branch.cell, 'branch', branch.sheet.name);
    // a value a side typed in an array's spill range is that side's change, not the array's output
    for (const [side, source] of [
      ['main', main],
      ['branch', branch],
    ] as const) {
      const anchor = this.typedInSpill(side, source, base);
      if (!anchor || !source.cell) continue;
      const typed: Content = { kind: 'value', value: source.cell.value, runs: source.cell.runs };
      if (side === 'main') mainContent = typed;
      else branchContent = typed;
      const spot = source.cell;
      const blocked = this.blockedSpills.get(at.planSheet.name) ?? [];
      blocked.push({
        r: at.r - (spot.r - anchor.r),
        c: at.c - (spot.c - anchor.c),
        at: toA1(at.r, at.c),
      });
      this.blockedSpills.set(at.planSheet.name, blocked);
    }
    const mainSame = sameContent(mainContent, baseContent);
    const branchSame = sameContent(branchContent, baseContent);
    // a formula whose ranges each side changed only by its own rows: its ranges cover every record
    const found = this.recordRanges(base, main, branch);
    // a record inserted at an end a side moved: asked (the nineteenth review, minor 1)
    let asked: Side | undefined;
    if (found?.ambiguous) {
      const decided = this.decideCell(at, base, main, branch, this.inDoubtSaid(found.inDoubt));
      if (decided === 'done') return;
      asked = decided;
    }
    const recorded = found?.ambiguous ? undefined : found;
    const records = recorded?.formula;
    const position0: Pos = { sheet: at.planSheet.name, r: at.r, c: at.c };
    // a side's own edit of the formula's text (a wrapper, a constant) is that side's change
    for (const side of recorded?.edited ?? []) {
      this.counts[side === 'main' ? 'fromMain' : 'fromBranch']++;
      this.changedBy[side].push(position0);
    }
    // a formula a side left as the starting point typed it, though its rows moved under it (a sort,
    // which Excel does not move references for): that side did not touch it (should 2)
    const asTyped = (source: SideCell): boolean =>
      !!source.cell?.formula && !!base.cell?.formula && source.cell.formula === base.cell.formula;
    // a formula held at Excel's stored value whose value a side changed (a link refreshed or
    // re-pointed): that side's change, its text as typed or not (the twenty-first review, must 2)
    const heldChanged = (source: SideCell): boolean =>
      !!source.cell &&
      heldAsStored(source.cell, source.sheet.name) &&
      !sameConstant(source.cell.value, base.cell?.value ?? null);
    const mainUnchanged =
      mainSame ||
      ((records !== undefined || asTyped(main) || this.movedOnly(base, 'main', main)) &&
        !heldChanged(main));
    const branchUnchanged =
      branchSame ||
      ((records !== undefined || asTyped(branch) || this.movedOnly(base, 'branch', branch)) &&
        !heldChanged(branch));
    const position: Pos = { sheet: at.planSheet.name, r: at.r, c: at.c };
    let take: Side = 'main';
    if (asked) take = asked;
    else if (records !== undefined && recorded?.edited.length === 1)
      // one side edited the formula's text (a wrapper, a constant): its cell, with its value
      take = recorded.edited[0];
    else if (mainUnchanged && branchUnchanged)
      // the copy that is the starting point's where the result has it; a break a side made is that
      // side's; a formula left as typed where the side's rows moved under it reads as that side's file
      take = brokenOnlyIn(branch, main)
        ? 'branch'
        : !branchSame && asTyped(branch) && records === undefined
          ? 'branch'
          : mainSame || !branchSame
            ? 'main'
            : 'branch';
    else if (mainUnchanged) {
      take = 'branch';
      this.counts.fromBranch++;
      this.changedBy.branch.push(position);
    } else if (branchUnchanged) {
      take = 'main';
      this.counts.fromMain++;
      this.changedBy.main.push(position);
    } else if (sameContent(mainContent, branchContent)) {
      take = brokenOnlyIn(branch, main) ? 'branch' : 'main';
      this.counts.both++;
    } else {
      const decided = this.decideCell(at, base, main, branch);
      if (decided === 'done') return;
      take = decided;
    }
    // a held formula taken from the side that changed its stored value: that value is Excel's
    const taken = take === 'main' ? main : take === 'branch' ? branch : undefined;
    if (taken && heldChanged(taken)) (this.changedBy.held ??= []).push(position);
    // formatting comes from the side that changed it, whichever side the content came from
    const baseFormat = formatSignature(base.cell);
    const branchChangedFormat =
      formatSignature(main.cell) === baseFormat && formatSignature(branch.cell) !== baseFormat;
    const styleSide: Side = branchChangedFormat ? 'branch' : 'main';
    const source = take === 'main' ? main : branch;
    const materialised = this.materialise(source.cell, take, source.sheet.name, at.r, at.c);
    // the record-covering formula, where it differs from the one taken: as written otherwise, so
    // what is known of a formula nothing moved (a "not recalculated" mark) still finds it
    if (materialised?.formula && records !== undefined) {
      const covering = this.sides.main.names(records);
      if (!sameFormula(covering, materialised.formula)) materialised.formula = covering;
    }
    const merged = this.checkNames(
      this.checkDangling(materialised, source, take, at.planSheet),
      source,
      take,
      at.planSheet,
      base,
    );
    const styleCell = styleSide === 'main' ? main : branch;
    const key = cellKey(at.r, at.c);
    if (merged) {
      merged.numFmt = styleCell.cell?.numFmt ?? merged.numFmt;
      merged.styleKey = styleCell.cell?.styleKey;
      merged.text = formatValue(merged.value, merged.numFmt);
      at.cells[key] = merged;
      this.noteRun(at, take, source, merged);
    }
    at.planSheet.styleFrom[key] = styleSource(styleSide, styleCell);
  }

  /**
   * Both sides changed the cell differently: record the conflict and apply
   * the decision. Returns the side to take, or 'done' when the decision
   * (revert, or a typed value) has been written already.
   */
  /**
   * What the question about a range's end says of the records in doubt: who
   * inserted which, by its row and label on that side (the twentieth review,
   * minor: the question named no record).
   */
  private inDoubtSaid(inDoubt: readonly InDoubt[] | undefined): string | undefined {
    if (!inDoubt?.length) return undefined;
    return inDoubt
      .map(({ side, sheet, row }) => {
        const model = this.sheetOf(side, sheet);
        const label = model && rowLabel(model, row);
        const mover = sideWho(side === 'main' ? 'branch' : 'main');
        return `${capitalFirst(sideWho(side))} inserted row ${row}${label ? ` (“${label}”)` : ''} at the end ${mover} moved this formula’s range to: whether the range takes that record in is yours to say.`;
      })
      .join(' ');
  }

  private decideCell(
    at: CellTarget,
    base: SideCell,
    main: SideCell,
    branch: SideCell,
    why?: string,
  ): Side | 'done' {
    const rowName = rowLabel(base.sheet, base.r, base.c) ?? rowLabel(main.sheet, main.r, main.c);
    const colName = colLabel(main.sheet, main.c, main.r);
    const conflict = cellConflict({
      sheetName: at.planSheet.name,
      r: at.r,
      c: at.c,
      baseSheetName: base.sheet.name,
      label: joinLabels(rowName, colName),
      base,
      main,
      branch,
    });
    if (why) conflict.description = `${conflict.description} ${why}`;
    const choice = this.log.decide(conflict, 'main');
    if (choice === 'branch') return 'branch';
    const key = cellKey(at.r, at.c);
    if (choice === 'base') {
      const reverted = this.materialise(base.cell, 'base', base.sheet.name, at.r, at.c);
      if (reverted) at.cells[key] = { ...reverted, numFmt: main.cell?.numFmt ?? reverted.numFmt };
      at.planSheet.styleFrom[key] = styleSource('main', main);
      return 'done';
    }
    const typed = typedText(choice);
    if (typed === undefined) return 'main';
    const parsed = typedChoice(typed, `${at.planSheet.name}!${toA1(at.r, at.c)}`);
    if (parsed.formula || (parsed.value !== null && parsed.value !== '')) {
      const numFmt = typedFormat(
        parsed.value,
        main.cell?.numFmt ?? branch.cell?.numFmt,
        parsed.format,
      );
      at.cells[key] = {
        r: at.r,
        c: at.c,
        formula: parsed.formula,
        value: parsed.value,
        numFmt,
        text: formatValue(parsed.value, numFmt),
      };
    }
    at.planSheet.styleFrom[key] = styleSource('main', main);
    return 'done';
  }
}

/** Where a merged cell is being written. */
interface CellTarget {
  planSheet: PlanSheet;
  cells: Record<string, CellModel>;
  r: number;
  c: number;
}

function styleSource(side: Side, from: SideCell): StyleSource {
  return { side, r: from.r, c: from.c };
}

/**
 * Merge the cells of every planned sheet. Counts cells taken from each side
 * into `counts`, records changed cells in `changedBy`, and fills each plan
 * sheet's `styleFrom`.
 */
/** Excel's value for an array formula whose results a cell's content blocks. */
const isSpillError = (value: CellValue): boolean =>
  typeof value === 'object' && value !== null && 'error' in value && value.error === '#SPILL!';

/** How many formulas a notice names before it counts the rest. */
const MAX_NAMED = 10;

/** A list of formulas as a notice names them, the first MAX_NAMED and a count of the rest. */
const named = (list: string[]) =>
  list.length > MAX_NAMED
    ? `${list.slice(0, MAX_NAMED).join(', ')} and ${list.length - MAX_NAMED} more`
    : list.join(', ');

export function mergeCells(
  planSheets: PlanSheet[],
  sources: MergeSources,
  log: ConflictLog,
  counts: CellMergeCounts,
  changedBy: ChangedCells,
  fromBase?: Record<Side, Map<string, SheetTransform>>,
  naming?: TableNaming,
  notices?: string[],
): SheetModel[] {
  return new CellMerger(
    planSheets,
    sources,
    log,
    counts,
    changedBy,
    fromBase,
    naming,
    notices,
  ).sheets();
}
