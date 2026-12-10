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
import { cellConflict, danglingReferenceConflict } from './conflicts';
import { AxisMap, canonicalFormula, transformFormula, type SheetTransform } from './formula';
import { colLabel, joinLabels, rowLabel } from './labels';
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
import { formatValue, parseUserInput, sameConstant, typedFormat } from './values';
import { InvalidEditError } from '../common/errors';
import { toA1 } from './a1';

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
}

export type MergeSources = Record<SourceSide, WorkbookModel>;

/** What a cell holds, in merged coordinates, for comparing the three sides. */
type Content =
  { kind: 'empty' } | { kind: 'formula'; formula: string } | { kind: 'value'; value: CellValue };

function sameContent(x: Content, y: Content): boolean {
  if (x.kind === 'empty') return y.kind === 'empty';
  if (x.kind === 'formula') return y.kind === 'formula' && x.formula === y.formula;
  // two constants: the same number only
  return y.kind === 'value' && sameConstant(x.value, y.value);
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

/** Merges the cells of every planned sheet. Fills each plan sheet's `styleFrom` on the way. */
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
  ) {
    this.sides = {
      main: { workbook: sources.main, lookup: transformsInto(planSheets, 'main', sources.main) },
      branch: {
        workbook: sources.branch,
        lookup: transformsInto(planSheets, 'branch', sources.branch),
      },
      base: { workbook: sources.base, lookup: transformsInto(planSheets, 'base', sources.base) },
    };
  }

  sheets(): SheetModel[] {
    return this.planSheets.map((planSheet) => this.mergeSheet(planSheet));
  }

  private sheetOf(side: SourceSide, name: string | undefined): SheetModel | undefined {
    if (!name) return undefined;
    return this.sides[side].workbook.sheets.find((sheet) => sheet.name === name);
  }

  private contentOf(cell: CellModel | undefined, side: SourceSide, sheetName: string): Content {
    if (!cell || isEmptyCell(cell)) return { kind: 'empty' };
    if (!cell.formula) return { kind: 'value', value: cell.value };
    const formula = transformFormula(cell.formula, sheetName, this.sides[side].lookup);
    return { kind: 'formula', formula: canonicalFormula(formula) };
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
    if (cell.formula)
      out.formula = transformFormula(cell.formula, sheetName, this.sides[side].lookup);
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
      else if (baseCell && mainCell) this.takeSide(at, 'main', mainCell);
      else if (baseCell && branchCell) this.takeSide(at, 'branch', branchCell);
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
    return { name: planSheet.name, hidden: template.hidden, rowCount, colCount, cells };
  }

  /** Take the cell from one side as it is, content and style. */
  private takeSide(at: CellTarget, side: Side, source: SideCell): void {
    const merged = this.checkDangling(
      this.materialise(source.cell, side, source.sheet.name, at.r, at.c),
      source,
      side,
      at.planSheet,
    );
    const key = cellKey(at.r, at.c);
    if (merged) at.cells[key] = merged;
    at.planSheet.styleFrom[key] = styleSource(side, source);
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
    const moved = transformFormula(was, base.sheet.name, (name) =>
      transforms.get(name.toLowerCase()),
    );
    return canonicalFormula(moved) === canonicalFormula(is);
  }

  /** All three sides have the cell: take the side that changed it, or ask. */
  private mergeThreeWay(at: CellTarget, base: SideCell, main: SideCell, branch: SideCell): void {
    const baseContent = this.contentOf(base.cell, 'base', base.sheet.name);
    const mainContent = this.contentOf(main.cell, 'main', main.sheet.name);
    const branchContent = this.contentOf(branch.cell, 'branch', branch.sheet.name);
    const mainSame = sameContent(mainContent, baseContent);
    const branchSame = sameContent(branchContent, baseContent);
    const mainUnchanged = mainSame || this.movedOnly(base, 'main', main);
    const branchUnchanged = branchSame || this.movedOnly(base, 'branch', branch);
    const position: Pos = { sheet: at.planSheet.name, r: at.r, c: at.c };
    let take: Side = 'main';
    if (mainUnchanged && branchUnchanged)
      // the copy that is the starting point's where the result has it; a break a side made is that side's
      take = brokenOnlyIn(branch, main) ? 'branch' : mainSame || !branchSame ? 'main' : 'branch';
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
    // formatting comes from the side that changed it, whichever side the content came from
    const baseFormat = formatSignature(base.cell);
    const branchChangedFormat =
      formatSignature(main.cell) === baseFormat && formatSignature(branch.cell) !== baseFormat;
    const styleSide: Side = branchChangedFormat ? 'branch' : 'main';
    const source = take === 'main' ? main : branch;
    const merged = this.checkDangling(
      this.materialise(source.cell, take, source.sheet.name, at.r, at.c),
      source,
      take,
      at.planSheet,
    );
    const styleCell = styleSide === 'main' ? main : branch;
    const key = cellKey(at.r, at.c);
    if (merged) {
      merged.numFmt = styleCell.cell?.numFmt ?? merged.numFmt;
      merged.styleKey = styleCell.cell?.styleKey;
      merged.text = formatValue(merged.value, merged.numFmt);
      at.cells[key] = merged;
    }
    at.planSheet.styleFrom[key] = styleSource(styleSide, styleCell);
  }

  /**
   * Both sides changed the cell differently: record the conflict and apply
   * the decision. Returns the side to take, or 'done' when the decision
   * (revert, or a typed value) has been written already.
   */
  private decideCell(
    at: CellTarget,
    base: SideCell,
    main: SideCell,
    branch: SideCell,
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
export function mergeCells(
  planSheets: PlanSheet[],
  sources: MergeSources,
  log: ConflictLog,
  counts: CellMergeCounts,
  changedBy: ChangedCells,
  fromBase?: Record<Side, Map<string, SheetTransform>>,
): SheetModel[] {
  return new CellMerger(planSheets, sources, log, counts, changedBy, fromBase).sheets();
}
