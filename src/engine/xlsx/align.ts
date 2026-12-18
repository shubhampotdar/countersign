/**
 * Which sheet, row and column of one workbook is which in another.
 *
 * - Sheets are matched by name, then by content similarity (renames).
 * - Rows and columns are aligned with the generic aligner (common/align.ts):
 *   exact anchors are rows (columns) whose cells have identical relative
 *   formula signatures; the gaps between them are paired by similarity, with
 *   a boost for rows that keep their label. Columns are aligned on the rows
 *   aligned so far and the other way round, twice.
 *
 * The four alignments of a sheet, and those of every sheet of one comparison,
 * share one work budget (common/align.ts): past it, rows and columns are
 * paired by position, and the alignment says so.
 */
import {
  AlignBudget,
  alignSequences,
  bagSimilarity,
  sortedBagSimilarity,
  type AlignPair,
} from '../common/align';
import { parseRange } from './a1';
import {
  AxisMap,
  lineShapeSignature,
  relativeSignature,
  scanRefs,
  shapeSignature,
} from './formula';
import { bothRead, widthAt } from './column-widths';
import { isTextCell } from './labels';
import { rowDisputes, type RowDispute, type RowLook } from './readings';
import {
  isEmptyCell,
  lineHolds,
  type CellModel,
  type SheetModel,
  type WorkbookModel,
  cellList,
} from './types';
import { valueToString } from './values';
import type { KeyNotUsedReason } from './key-reasons';

export interface SheetAlignment {
  /** 0-based indices: row = index + 1 */
  rows: AlignPair[];
  cols: AlignPair[];
  /**
   * Set when the work budget ran out and some rows or columns were paired by
   * position instead of by content: the alignment is coarser than usual.
   */
  coarse?: { rows: boolean; cols: boolean };
  /**
   * Rows whose record another pairing reads differently, about as cheaply
   * (readings.ts): the merge asks which was meant when the other side edited
   * one of them. Absent when the rows were given or paired coarsely.
   */
  disputes?: RowDispute[];
  /** what the rows were matched by (E5): the key column used, a chosen one not used, the columns that could key them */
  keys?: RowKeysFound;
}

/** A key column of the old sheet: its number (1-based) and the text above its first record ('' when none). */
export interface KeyColumnFound {
  column: number;
  header: string;
}

/** What a sheet's rows were matched by (diff.ts `rowMatching`). */
export interface RowKeysFound {
  /** the column whose values paired the rows; `named` when the person chose it */
  used?: KeyColumnFound & { named: boolean };
  /**
   * a column the person chose that does not key the rows: a value in it twice
   * (in either version), a record with nothing in it, or nothing in it at all
   * in one of the versions (or the column gone), or no value in it in both
   * versions (it pairs no rows)
   */
  notUsed?: KeyColumnFound & { why: KeyNotUsedReason };
  /** the columns that could key the rows: a value in every record, all text or all whole numbers, none twice, in both versions */
  keyable: Array<KeyColumnFound & { kind: 'text' | 'number' }>;
  /**
   * the chosen key's column in each version (1-based) where it paired rows: a
   * record deleted at one place and added at another with the same key moved
   * (moves.ts), however the rest of it changed
   */
  movedBy?: KeyColumns;
  /** the old rows (0-based) the chosen key paired: no other reading of them is asked about */
  keyedRows?: { a0: number; a1: number };
}

/** A key column in the old version and the new (1-based). */
export interface KeyColumns {
  a: number;
  b: number;
}

/** The key column chosen for a sheet (1-based, the old sheet's), and where the rows' alignment reports what it used. */
interface KeyChoice {
  named?: number;
  found: RowKeysFound;
  /** the heading of the chosen column, where it could key the rows */
  namedHeader?: string;
}

/** One sheet of the old workbook and its counterpart in the new one, by index. */
export type SheetPair = { a: number; b: number } | { a: number; b: null } | { a: null; b: number };

export interface WorkbookMatch {
  /** old sheet index -> new sheet index (null when the sheet was removed or added) */
  pairs: SheetPair[];
}

/**
 * Two unmatched sheets at least this alike are the same sheet renamed: half
 * of their cells, compared by formula shape or value, are the same.
 */
const RENAME_SIMILARITY = 0.5;

/**
 * Minimum similarity for pairing columns inside a gap (unequal and equal
 * sizes). An equal-size gap is most often the same columns edited, so the
 * bar is low there.
 */
const COLUMN_THRESHOLD = 0.4;
const COLUMN_EQUAL_GAP_THRESHOLD = 0.1;

/** The same for rows. Rows have fewer cells than columns, so one edit weighs more and the bar is lower. */
const ROW_THRESHOLD = 0.3;
const ROW_EQUAL_GAP_THRESHOLD = 0.15;

/**
 * How alike a line is to one that is empty on the other side: nothing says it
 * was deleted and another inserted, so where both sides hold as many lines it
 * is the same line with cells typed into it (or cleared), paired at the
 * equal-gap bar; where they do not, it stays below the bar and is not paired.
 * Without this, typing into an empty column read as that column deleted and a
 * new one inserted, and a merge rebuilt the file for it.
 */
const emptyLine = (equalGapThreshold: number): number => equalGapThreshold;

/**
 * How alike two rows of formulas are at least when their cells sit in the
 * same columns, however different the formulas: a formula belongs to its
 * place, so where both sides hold as many rows it is the same row
 * rewritten, paired at the equal-gap bar; where they do not, it stays below
 * the bar. Rows of values are records, which a side may replace. Without it the only formula of a sheet's last
 * row rewritten read as that row deleted and another inserted, and what lay
 * below moved up a row (eleventh review, should 2).
 */
const sameColumnsLine = (equalGapThreshold: number): number => equalGapThreshold;

/**
 * Column similarity mixes formula shapes with cached values: time-series
 * columns often share every formula shape, and their values break the tie.
 */
const COLUMN_SHAPE_WEIGHT = 0.8;
const COLUMN_VALUE_WEIGHT = 0.2;

/**
 * What two rows gain, at most, for formulas written alike, character for
 * character: enough to break a tie, never enough to pair two rows. Below a
 * row put in or taken out, formulas that reach above it keep their text and
 * change their relative shape, and a column of them all have one loose
 * shape; without this, the pairing could not tell where the row went, and
 * paired each row with its neighbour (the real-file run: a row deleted read
 * as the block's last row gone, with 51 conflicts asked).
 */
const WRITTEN_TIE = 0.01;

/** A label cell counts this many times as much as a number when comparing two rows. */
const ROW_TEXT_WEIGHT = 3;

/**
 * Similarity granted to two rows (columns) with the same label, which clears
 * every pairing threshold: a row whose formulas were all rewritten is still
 * the same row.
 */
const SAME_LABEL_SIMILARITY = 0.65;

/**
 * Similarity granted to two rows holding a single constant in the same place
 * (a title, a note, one input): enough to pair them, less than a shared label.
 * A row whose only cell was retyped is the same row with a new value, not a
 * row deleted and another inserted.
 */
const SAME_LONE_CONSTANT_SIMILARITY = 0.5;

/** Joins the cell signatures of a row or column into one signature. */
const SIGNATURE_SEPARATOR = '\u0001';

/** Maps a referenced sheet name to the name it is compared under (for renamed sheets). */
type SheetAlias = ((name: string) => string) | undefined;

/** A cell's signature for exact matching; references to other sheets by their shape (relativeSignature). */
function strongSignature(cell: CellModel, ownSheet: string, alias?: SheetAlias): string {
  if (cell.formula) return 'F' + relativeSignature(cell.formula, cell.r, cell.c, alias, ownSheet);
  return 'V' + valueToString(cell.value);
}

function looseSignature(cell: CellModel): string {
  if (cell.formula) return 'F' + shapeSignature(cell.formula);
  return 'V' + valueToString(cell.value);
}

/** A cell's signature for pairing rows and columns by similarity (lineShapeSignature). */
function pairingSignature(cell: CellModel): string {
  if (cell.formula) return 'F' + lineShapeSignature(cell.formula);
  return 'V' + valueToString(cell.value);
}

/**
 * Per-sheet lookups computed once per comparison: signatures of every cell
 * (formula signatures are the expensive part), cells by row and column, and
 * the label of each row and column.
 */
/** Numbers for strings, the same number for the same string on either side of a comparison. */
class Interner {
  private readonly ids = new Map<string, number>();

  /** The number of `text`. */
  id(text: string): number {
    let id = this.ids.get(text);
    if (id === undefined) {
      id = this.ids.size;
      this.ids.set(text, id);
    }
    return id;
  }
}

interface SheetIndex {
  sheet: SheetModel;
  /** numbers for signatures and values, shared by the two sheets compared */
  ids: Interner;
  /** each cell's strong and loose signature, as numbers from `ids` */
  strong: Map<CellModel, number>;
  loose: Map<CellModel, number>;
  byRow: Map<number, CellModel[]>;
  byCol: Map<number, CellModel[]>;
  /** first text constant in each row / column (its label) */
  rowLabels: Map<number, string>;
  colLabels: Map<number, string>;
  /** rows / columns holding exactly one cell, a constant (titles, notes, inputs): its position on the other axis */
  loneConstantInRow: Map<number, number>;
  loneConstantInCol: Map<number, number>;
  /** the cells an array formula fills (not the formula itself): its output, not anyone's entry */
  computed: Set<CellModel>;
}

function pushTo<K, V>(map: Map<K, V[]>, key: K, value: V): void {
  const list = map.get(key);
  if (list) list.push(value);
  else map.set(key, [value]);
}

/** A constant that shows something: what a title, a note or an input is. */
function isLoneConstant(cell: CellModel): boolean {
  return !cell.formula && !isEmptyCell(cell);
}

/** A sheet's cells in reading order, with what `indexSheet` reads of each: what depends on the sheet alone. */
interface SheetSignatures {
  cells: CellModel[];
  computed: Set<CellModel>;
  strong: string[];
  loose: string[];
}

/**
 * Each sheet's signatures, worked out once (without renames to read through):
 * the merge aligns the starting point with each side, so its sheets were
 * indexed twice, a second of signatures at the merge budget (bar case
 * merge-budget-rebuild).
 */
const signaturesKept = new WeakMap<SheetModel, SheetSignatures>();

function signaturesOf(sheet: SheetModel, alias?: SheetAlias): SheetSignatures {
  const known = alias ? undefined : signaturesKept.get(sheet);
  if (known) return known;
  // in reading order, so the first text cell of a row or column is its label
  const cells = Object.values(sheet.cells);
  cells.sort((x, y) => x.r - y.r || x.c - y.c);
  const spilled = spilledCells(cells);
  const made: SheetSignatures = { cells, computed: new Set(), strong: [], loose: [] };
  for (const cell of cells) {
    const from = spilled.get(cell);
    // a cell an array formula spills into holds its output: it is that formula's, where it is in it
    made.strong.push(
      from
        ? `A${cell.r - from.r},${cell.c - from.c}${strongSignature(from, sheet.name, alias)}`
        : strongSignature(cell, sheet.name, alias),
    );
    made.loose.push(
      from
        ? `A${cell.r - from.r},${cell.c - from.c}${pairingSignature(from)}`
        : pairingSignature(cell),
    );
    if (from && from !== cell) made.computed.add(cell);
  }
  if (!alias) signaturesKept.set(sheet, made);
  return made;
}

function indexSheet(sheet: SheetModel, ids: Interner, alias?: SheetAlias): SheetIndex {
  const index: SheetIndex = {
    sheet,
    ids,
    strong: new Map(),
    loose: new Map(),
    byRow: new Map(),
    byCol: new Map(),
    rowLabels: new Map(),
    colLabels: new Map(),
    loneConstantInRow: new Map(),
    loneConstantInCol: new Map(),
    computed: new Set(),
  };
  const { cells, computed, strong, loose } = signaturesOf(sheet, alias);
  for (const cell of computed) index.computed.add(cell);
  for (const [i, cell] of cells.entries()) {
    index.strong.set(cell, ids.id(strong[i]));
    index.loose.set(cell, ids.id(loose[i]));
    pushTo(index.byRow, cell.r, cell);
    pushTo(index.byCol, cell.c, cell);
    const text = isTextCell(cell) ? String(cell.value).trim() : '';
    if (text) {
      if (!index.rowLabels.has(cell.r)) index.rowLabels.set(cell.r, text);
      if (!index.colLabels.has(cell.c)) index.colLabels.set(cell.c, text);
    }
  }
  for (const [r, list] of index.byRow)
    if (list.length === 1 && isLoneConstant(list[0])) index.loneConstantInRow.set(r, list[0].c);
  for (const [c, list] of index.byCol)
    if (list.length === 1 && isLoneConstant(list[0])) index.loneConstantInCol.set(c, list[0].r);
  return index;
}

/**
 * The cells an array formula spills into (its first cell left out), each with
 * the formula's cell: their values are its output, which changes with what it
 * reads, so a row (or column) they are in is matched by the formula, not by
 * them. Before, a row whose input changed was all changed (the input and the
 * value spilled beside it) and could be taken for a row deleted and another
 * inserted, which an array over it made a conflict (the tenth review's
 * not-reached spills).
 */
export function spilledCells(cells: readonly CellModel[]): Map<CellModel, CellModel> {
  const out = new Map<CellModel, CellModel>();
  const anchors = cells.filter((cell) => cell.spill && cell.formula);
  if (!anchors.length) return out;
  const byRow = new Map<number, CellModel[]>();
  for (const cell of cells) pushTo(byRow, cell.r, cell);
  for (const anchor of anchors) {
    let box: { r1: number; c1: number; r2: number; c2: number };
    try {
      box = parseRange(anchor.spill as string);
    } catch {
      continue;
    }
    for (let r = box.r1; r <= box.r2; r++)
      for (const cell of byRow.get(r) ?? [])
        if (cell !== anchor && cell.c >= box.c1 && cell.c <= box.c2 && !cell.formula)
          out.set(cell, anchor);
  }
  return out;
}

/**
 * Inside a gap between exact matches, two rows (or columns) with the same
 * label are the same row even if every formula in it changed (a growth
 * formula rewritten across 120 months is a formula change, not a deleted and
 * an inserted row). A constant that is the only cell of its row (a title, a
 * note, an input) pairs with one in the same place.
 */
function labelBoost(
  similarity: number,
  labelA: string | undefined,
  labelB: string | undefined,
  loneA: number | undefined,
  loneB: number | undefined,
): number {
  if (labelA && labelA === labelB) return Math.max(similarity, SAME_LABEL_SIMILARITY);
  if (loneA !== undefined && loneA === loneB)
    return Math.max(similarity, SAME_LONE_CONSTANT_SIMILARITY);
  return similarity;
}

/** Where a row (column) sits among the paired ones, or -1 when it is not paired. */
type Position = (line: number) => number;

/**
 * The exact signature of a row or column: the cells it holds at paired
 * positions, each with its position. Empty positions are left out, so the
 * work follows the cells, not the size of the sheet: a lone cell at XFD1048576
 * does not make every row sixteen thousand columns wide. Cells come in
 * reading order and positions grow with it, so no sorting is needed.
 */
function lineSignature(
  index: SheetIndex,
  cells: CellModel[] | undefined,
  position: (cell: CellModel) => number,
): string {
  if (!cells) return '';
  // built without an array of parts: one is made for each of a million rows
  let signature = '';
  for (const cell of cells) {
    const at = position(cell);
    if (at < 0) continue;
    const part = `${at}:${index.strong.get(cell)}`;
    signature = signature ? signature + SIGNATURE_SEPARATOR + part : part;
  }
  return signature;
}

/**
 * The lines paired so far, in order: the 1-based line of the k-th pair on
 * each side, and k for each line (-1 when it is not paired). Typed arrays,
 * as a sheet reaching row 1,048,576 pairs a million rows.
 */
interface PairedLines {
  a: Int32Array;
  b: Int32Array;
  atA: Int32Array;
  atB: Int32Array;
}

function pairedLines(pairs: AlignPair[], lengthA: number, lengthB: number): PairedLines {
  let count = 0;
  for (const pair of pairs) if (pair.a !== null && pair.b !== null) count++;
  const paired: PairedLines = {
    a: new Int32Array(count),
    b: new Int32Array(count),
    atA: new Int32Array(lengthA + 1).fill(-1),
    atB: new Int32Array(lengthB + 1).fill(-1),
  };
  let k = 0;
  for (const pair of pairs) {
    if (pair.a === null || pair.b === null) continue;
    paired.a[k] = pair.a + 1;
    paired.b[k] = pair.b + 1;
    paired.atA[pair.a + 1] = k;
    paired.atB[pair.b + 1] = k;
    k++;
  }
  return paired;
}

/** Where each line sits among the paired ones, on one side. */
function positionIn(at: Int32Array): Position {
  return (line) => (line < at.length ? at[line] : -1);
}

/** Every line of the sheet, in order, as when nothing is paired yet. */
const everyLine: Position = (line) => line - 1;

const NO_CELLS = new Int32Array(0);

/** The signature a missing cell is compared as: none. */
const MISSING = '';

/** Each column's bags of formula shapes and of values, as sorted numbers for `sortedBagSimilarity`. */
interface ColumnBags {
  shapes: Map<number, Int32Array>;
  values: Map<number, Int32Array>;
}

/** The column bags of each sheet, made once: they do not depend on how rows are paired. */
const columnBagsOf = new WeakMap<SheetIndex, ColumnBags>();

function columnBags(index: SheetIndex): ColumnBags {
  let bags = columnBagsOf.get(index);
  if (bags) return bags;
  bags = { shapes: new Map(), values: new Map() };
  for (const [c, cells] of index.byCol) {
    const shape = new Int32Array(cells.length);
    const value = new Int32Array(cells.length);
    cells.forEach((cell, k) => {
      shape[k] = index.loose.get(cell) ?? index.ids.id(MISSING);
      value[k] = index.ids.id(valueToString(cell.value));
    });
    bags.shapes.set(c, shape.toSorted());
    bags.values.set(c, value.toSorted());
  }
  columnBagsOf.set(index, bags);
  return bags;
}

/** Each column's exact signature over the paired rows ('' for an empty column). */
function columnSignatures(index: SheetIndex, rowPosition: Position): string[] {
  const at = (cell: CellModel): number => rowPosition(cell.r);
  return Array.from({ length: index.sheet.colCount }, (_, k) =>
    lineSignature(index, index.byCol.get(k + 1), at),
  );
}

/**
 * What a row's formulas read on other sheets, each reference by the cells it
 * points at (the exact signature reads them by shape only): '' for a row
 * that reads no other sheet. A row moved by a row put in or taken out above
 * it still reads the same cells there. Worked out as the alignment asks.
 */
const elsewhereKept = new WeakMap<SheetIndex, Map<number, string>>();

function elsewhere(index: SheetIndex, column: Position, r: number): string {
  let kept = elsewhereKept.get(index);
  if (!kept) {
    kept = new Map();
    elsewhereKept.set(index, kept);
  }
  let key = kept.get(r);
  if (key === undefined) {
    key = '';
    const own = index.sheet.name.toUpperCase();
    for (const cell of index.byRow.get(r) ?? NO_LINE) {
      if (!cell.formula?.includes('!') || column(cell.c) < 0) continue;
      let read = '';
      for (const ref of scanRefs(cell.formula))
        if (ref.sheet && ref.sheet.toUpperCase() !== own)
          read += `${ref.sheet.toUpperCase()}!${ref.kind}${ref.r1},${ref.c1},${ref.r2},${ref.c2};`;
      // a cell that reads no other sheet (a #REF! holds a ! too) adds nothing
      if (read) key += `${column(cell.c)}:${read}${SIGNATURE_SEPARATOR}`;
    }
    kept.set(r, key);
  }
  return key;
}

/** Each row's exact signature over the paired columns ('' for an empty row). */
function rowSignatures(index: SheetIndex, column: Position): string[] {
  const at = (cell: CellModel): number => column(cell.c);
  return Array.from({ length: index.sheet.rowCount }, (_, k) =>
    lineSignature(index, index.byRow.get(k + 1), at),
  );
}

/** A column's bag, empty for a column without cells. */
function bagOf(bags: Map<number, Int32Array>, c: number): Int32Array {
  return bags.get(c) ?? NO_CELLS;
}

/** What comparing a line costs: its cells, once for each bag or lookup the similarity makes of them. */
function lineWeight(lines: Map<number, CellModel[]>, bags: number): (i: number) => number {
  return (i) => bags * (lines.get(i + 1)?.length ?? 0);
}

/** Align columns, comparing them over the row pairs found so far (all rows the first time). */
function alignColumns(
  indexA: SheetIndex,
  indexB: SheetIndex,
  rows: PairedLines | null,
  budget: AlignBudget,
): AlignPair[] {
  const bagsA = columnBags(indexA);
  const bagsB = columnBags(indexB);
  const signaturesA = columnSignatures(indexA, rows ? positionIn(rows.atA) : everyLine);
  const signaturesB = columnSignatures(indexB, rows ? positionIn(rows.atB) : everyLine);
  const pairs = alignSequences(signaturesA, signaturesB, {
    // shapes and values: two bags of each column
    weightA: lineWeight(indexA.byCol, 2),
    weightB: lineWeight(indexB.byCol, 2),
    budget,
    similarity: (i, j) => {
      const emptyA = !bagOf(bagsA.shapes, i + 1).length;
      if (emptyA !== !bagOf(bagsB.shapes, j + 1).length)
        return emptyLine(COLUMN_EQUAL_GAP_THRESHOLD);
      return labelBoost(
        COLUMN_SHAPE_WEIGHT *
          sortedBagSimilarity(bagOf(bagsA.shapes, i + 1), bagOf(bagsB.shapes, j + 1)) +
          COLUMN_VALUE_WEIGHT *
            sortedBagSimilarity(bagOf(bagsA.values, i + 1), bagOf(bagsB.values, j + 1)),
        indexA.colLabels.get(i + 1),
        indexB.colLabels.get(j + 1),
        indexA.loneConstantInCol.get(i + 1),
        indexB.loneConstantInCol.get(j + 1),
      );
    },
    threshold: COLUMN_THRESHOLD,
    equalGapThreshold: COLUMN_EQUAL_GAP_THRESHOLD,
  });
  // a column under a different header is another column, swapped in
  return inPlace(pairs, (a, b) => {
    const [labelA, labelB] = [indexA.colLabels.get(a + 1), indexB.colLabels.get(b + 1)];
    return labelA === undefined || labelB === undefined || labelA === labelB;
  });
}

/** Whether a pair is a line inserted or deleted. */
const insertedOrDeleted = (pair: AlignPair | undefined): boolean =>
  pair?.kind === 'deleted' || pair?.kind === 'inserted';

/**
 * One column deleted and one inserted at the same place, right after the
 * same pair of columns: that is one column whose every cell changed (an
 * array formula edited, a column of values typed over), not a column
 * removed and another added, unless their headers say they are different
 * columns. Excel has no edit that does both at once, and reading it as two
 * would move every column after it for nothing.
 */
function inPlace(pairs: AlignPair[], same: (a: number, b: number) => boolean): AlignPair[] {
  const out: AlignPair[] = [];
  let lastA = -1;
  let lastB = -1;
  for (let i = 0; i < pairs.length; i++) {
    const one = pairs[i];
    const next = pairs[i + 1];
    if (
      next &&
      one.kind !== next.kind &&
      (one.kind === 'deleted' || one.kind === 'inserted') &&
      (next.kind === 'deleted' || next.kind === 'inserted')
    ) {
      const a = (one.kind === 'deleted' ? one.a : next.a) as number;
      const b = (one.kind === 'inserted' ? one.b : next.b) as number;
      const after = pairs[i + 2];
      const before = pairs[i - 1];
      // one of each, alone between columns that stayed
      const lone = !insertedOrDeleted(after) && !insertedOrDeleted(before);
      if (lone && a === lastA + 1 && b === lastB + 1 && same(a, b)) {
        out.push({ a, b, kind: 'similar' });
        lastA = a;
        lastB = b;
        i++;
        continue;
      }
    }
    out.push(one);
    if (one.a !== null) lastA = one.a;
    if (one.b !== null) lastB = one.b;
  }
  return out;
}

/** Most lines an insertion and a deletion that cancel may enclose and still be read again by position. */
const SHIFT_WINDOW = 16;

/**
 * A line inserted and one deleted with only paired lines between them, the
 * two moving those lines by one: no Excel edit does that, and a sheet whose
 * lines kept their count seldom had it done in two. Read by position
 * instead, each line changed in place, when every line is still like its
 * place's (`threshold`) and together they explain the sheet at least as well
 * (each exact pair counts one, a line inserted or deleted none). Without it a
 * row whose new values happened to equal the row above's at the starting
 * point paired with that row, and the merge moved the other side's edit of
 * the row to the next one, or deleted a row nobody deleted (side-changed
 * test, after round 11).
 *
 * Never where a record moved: a line whose text is not its place's
 * (`sameRecord`) is another record, a name deleted here and another put
 * there, and reading those by position would move the other side's edit of
 * one record onto another (moved-records test, the twelfth review).
 */
function unshifted(
  pairs: AlignPair[],
  similarity: (a: number, b: number) => number,
  threshold: number,
  sameRecord: (a: number, b: number) => boolean = () => true,
): AlignPair[] {
  const out: AlignPair[] = [];
  for (let i = 0; i < pairs.length; i++) {
    const first = pairs[i];
    out.push(first);
    if (!insertedOrDeleted(first) || insertedOrDeleted(pairs[i - 1])) continue;
    let j = i + 1;
    while (j < pairs.length && j - i <= SHIFT_WINDOW && !insertedOrDeleted(pairs[j])) j++;
    const last = pairs[j];
    if (j === i + 1 || !last || !insertedOrDeleted(last) || last.kind === first.kind) continue;
    if (insertedOrDeleted(pairs[j + 1])) continue;
    const between = pairs.slice(i + 1, j);
    const a0 = first.kind === 'deleted' ? (first.a as number) : (between[0].a as number);
    const b0 = first.kind === 'inserted' ? (first.b as number) : (between[0].b as number);
    const length = between.length + 1;
    let now = 0;
    for (const pair of between)
      now += pair.kind === 'exact' ? 1 : similarity(pair.a as number, pair.b as number);
    let placed = 0;
    let alike = true;
    for (let k = 0; k < length && alike; k++) {
      const score = similarity(a0 + k, b0 + k);
      placed += score;
      alike = score >= threshold && sameRecord(a0 + k, b0 + k);
    }
    if (!alike || placed < now) continue;
    out.pop();
    for (let k = 0; k < length; k++) out.push({ a: a0 + k, b: b0 + k, kind: 'similar' });
    i = j;
  }
  return out;
}

/**
 * A row paired as like another though its text is not that row's, while the
 * row it does match, text for text, was left unpaired: two records, one
 * moved (the draft swapped two and inserted one above them, say), not one
 * record edited. Read as the one deleted and the other inserted, so the
 * other side's edit of the record is not put on the record that took its
 * place; a line of numbers alone has no text to tell (`unshifted`).
 */
function recordsApart(
  pairs: AlignPair[],
  keyA: (a: number) => string | undefined,
  keyB: (b: number) => string | undefined,
): AlignPair[] {
  const unpairedA = new Set<string>();
  const unpairedB = new Set<string>();
  for (const pair of pairs) {
    const key =
      pair.kind === 'deleted' ? keyA(pair.a) : pair.kind === 'inserted' ? keyB(pair.b) : undefined;
    if (key !== undefined) (pair.kind === 'deleted' ? unpairedA : unpairedB).add(key);
  }
  if (!unpairedA.size && !unpairedB.size) return pairs;
  const out: AlignPair[] = [];
  for (const pair of pairs) {
    if (pair.kind === 'similar') {
      const [a, b] = [keyA(pair.a), keyB(pair.b)];
      if (
        a !== b &&
        ((a !== undefined && unpairedB.has(a)) || (b !== undefined && unpairedA.has(b)))
      ) {
        out.push({ a: pair.a, b: null, kind: 'deleted' }, { a: null, b: pair.b, kind: 'inserted' });
        continue;
      }
    }
    out.push(pair);
  }
  return out;
}

/**
 * The cells of every row of one sheet in the paired columns, for comparing
 * rows, in flat arrays (a sheet reaches a million rows, and an object or
 * array a row weighs more than the cells in it): row r's cells are
 * [start[r], start[r + 1]), each with the column pair it sits in
 * (ascending), its loose signature as a number, and whether it holds text.
 */
interface RowCells {
  start: Int32Array;
  at: Int32Array;
  loose: Int32Array;
  /** the cell as written: a formula's text, or its loose signature for a constant */
  written: Int32Array;
  text: Uint8Array;
  /** whether the cell is an array formula's output */
  computed: Uint8Array;
}

const NO_LINE: CellModel[] = [];

function rowCells(index: SheetIndex, column: Position): RowCells {
  const rows = index.sheet.rowCount;
  const start = new Int32Array(rows + 2);
  let count = 0;
  for (let r = 1; r <= rows; r++) {
    start[r] = count;
    for (const cell of index.byRow.get(r) ?? NO_LINE) if (column(cell.c) >= 0) count++;
  }
  start[rows + 1] = count;
  const cells: RowCells = {
    start,
    at: new Int32Array(count),
    loose: new Int32Array(count),
    written: new Int32Array(count),
    text: new Uint8Array(count),
    computed: new Uint8Array(count),
  };
  const { at, loose, written, text, computed } = cells;
  const missing = index.ids.id(MISSING);
  let k = 0;
  for (let r = 1; r <= rows; r++) {
    for (const cell of index.byRow.get(r) ?? NO_LINE) {
      const position = column(cell.c);
      if (position < 0) continue;
      // into place by position: positions follow the columns' order, so this rarely moves one
      let p = k;
      for (; p > start[r] && at[p - 1] > position; p--) {
        at[p] = at[p - 1];
        loose[p] = loose[p - 1];
        written[p] = written[p - 1];
        text[p] = text[p - 1];
        computed[p] = computed[p - 1];
      }
      at[p] = position;
      loose[p] = index.loose.get(cell) ?? missing;
      written[p] = cell.formula ? index.ids.id(`W${cell.formula}`) : loose[p];
      text[p] = isTextCell(cell) ? 1 : 0;
      computed[p] = index.computed.has(cell) ? 1 : 0;
      k++;
    }
  }
  return cells;
}

/** A row's text cells, each by its column and loose signature: undefined for a row with none. */
const textKey = (rows: RowCells, i: number): string | undefined => {
  let key = '';
  for (let p = rows.start[i + 1]; p < rows.start[i + 2]; p++)
    if (rows.text[p] === 1) key += `${rows.at[p]}:${rows.loose[p]};`;
  return key || undefined;
};

/** Align rows, comparing them over the column pairs found so far. */
function alignRows(
  indexA: SheetIndex,
  indexB: SheetIndex,
  cols: PairedLines,
  budget: AlignBudget,
  choice?: KeyChoice,
): AlignPair[] {
  const columnA = positionIn(cols.atA);
  const columnB = positionIn(cols.atB);
  const missing = indexA.ids.id(MISSING);
  const rowsA = rowCells(indexA, columnA);
  const rowsB = rowCells(indexB, columnB);
  /** rows whose every cell holds a formula */
  const formulaRows = (index: SheetIndex): Set<number> => {
    const out = new Set<number>();
    for (const [r, cells] of index.byRow)
      if (cells.length && cells.every((cell) => cell.formula !== undefined)) out.add(r);
    return out;
  };
  const formulasA = formulaRows(indexA);
  const formulasB = formulaRows(indexB);
  // labels more than one row holds (Cash, Revenue down a journal): no record's name, so a row
  // holding one is scored like any other (the fourteenth review, should 2)
  const repeatedLabels = (index: SheetIndex): Set<string> => {
    const seen = new Set<string>();
    const out = new Set<string>();
    for (const label of index.rowLabels.values()) {
      if (seen.has(label)) out.add(label);
      seen.add(label);
    }
    return out;
  };
  const repeatedA = repeatedLabels(indexA);
  const repeatedB = repeatedLabels(indexB);
  const similarity = (i: number, j: number): number => {
    const [labelA, labelB] = [indexA.rowLabels.get(i + 1), indexB.rowLabels.get(j + 1)];
    const named =
      !(labelA !== undefined && repeatedA.has(labelA)) &&
      !(labelB !== undefined && repeatedB.has(labelB));
    let total = 0;
    let same = 0;
    // every paired column where either row has a cell, each once, in order
    let p = rowsA.start[i + 1];
    const endA = rowsA.start[i + 2];
    let q = rowsB.start[j + 1];
    const endB = rowsB.start[j + 2];
    if ((p === endA) !== (q === endB)) return emptyLine(ROW_EQUAL_GAP_THRESHOLD);
    let sameColumns = true;
    let differing = 0;
    let sameWritten = 0;
    while (p < endA || q < endB) {
      const atA = p < endA ? rowsA.at[p] : Infinity;
      const atB = q < endB ? rowsB.at[q] : Infinity;
      if (atA !== atB) sameColumns = false;
      const looseA = atA <= atB ? rowsA.loose[p] : missing;
      const looseB = atB <= atA ? rowsB.loose[q] : missing;
      const text = (atA <= atB && rowsA.text[p] === 1) || (atB <= atA && rowsB.text[q] === 1);
      const weight = text && named ? ROW_TEXT_WEIGHT : 1;
      total += weight;
      if (looseA === looseB) same += weight;
      else differing++;
      if (atA === atB && rowsA.written[p] === rowsB.written[q]) sameWritten++;
      if (atA <= atB) p++;
      if (atB <= atA) q++;
    }
    // another label and more changed besides: another record, one deleted and one put in its place,
    // not one edited (a label alone changed is one record renamed)
    if (named && labelA !== undefined && labelB !== undefined && labelA !== labelB && differing > 1)
      return 0;
    const alike = labelBoost(
      total === 0 ? 1 : same / total,
      indexA.rowLabels.get(i + 1),
      indexB.rowLabels.get(j + 1),
      indexA.loneConstantInRow.get(i + 1),
      indexB.loneConstantInRow.get(j + 1),
    );
    const pairing =
      sameColumns && formulasA.has(i + 1) && formulasB.has(j + 1)
        ? Math.max(alike, sameColumnsLine(ROW_EQUAL_GAP_THRESHOLD))
        : alike;
    const columns = Math.max(endA - rowsA.start[i + 1], endB - rowsB.start[j + 1]);
    return pairing + WRITTEN_TIE * (columns ? sameWritten / columns : 0);
  };
  const pairs = alignSequences(rowSignatures(indexA, columnA), rowSignatures(indexB, columnB), {
    similarity,
    // each cell is looked up on both sides
    weightA: lineWeight(indexA.byRow, 2),
    weightB: lineWeight(indexB.byRow, 2),
    budget,
    threshold: ROW_THRESHOLD,
    equalGapThreshold: ROW_EQUAL_GAP_THRESHOLD,
    uncross: true,
    alike: (i, j) => elsewhere(indexA, columnA, i + 1) === elsewhere(indexB, columnB, j + 1),
  });
  // two rows are one record when their text agrees, column by column: a name is not a number that
  // happened to come out the same
  const sameRecord = (i: number, j: number): boolean => {
    let p = rowsA.start[i + 1];
    const endA = rowsA.start[i + 2];
    let q = rowsB.start[j + 1];
    const endB = rowsB.start[j + 2];
    while (p < endA || q < endB) {
      const atA = p < endA ? rowsA.at[p] : Infinity;
      const atB = q < endB ? rowsB.at[q] : Infinity;
      const textA = atA <= atB && rowsA.text[p] === 1;
      const textB = atB <= atA && rowsB.text[q] === 1;
      if ((textA || textB) && (atA !== atB || rowsA.loose[p] !== rowsB.loose[q])) return false;
      if (atA <= atB) p++;
      if (atB <= atA) q++;
    }
    return true;
  };
  // the rest of a row like the row at its place, the key aside: a value repeated down its column
  // in the block (a status, a region) says nothing either way
  const alikeApartFromKey = (i: number, j: number, block: KeyedBlock): Likeness => {
    const repeated = repeatsIn(block);
    let total = 0;
    let same = 0;
    let p = rowsA.start[i + 1];
    const endA = rowsA.start[i + 2];
    let q = rowsB.start[j + 1];
    const endB = rowsB.start[j + 2];
    // a row emptied in place (its cells cleared, or its row element gone) is that row, cleared:
    // it holds nothing to say it is another record
    if (q === endB) return 'nothing-to-tell';
    while (p < endA || q < endB) {
      const atA = p < endA ? rowsA.at[p] : Infinity;
      const atB = q < endB ? rowsB.at[q] : Infinity;
      const at = Math.min(atA, atB);
      const looseA = atA === at ? rowsA.loose[p] : missing;
      const looseB = atB === at ? rowsB.loose[q] : missing;
      // an array formula's output follows its formula: it says nothing of which record a row is
      // (a formula's own text is compared: rewriting it is an edit)
      const computed =
        (atA === at && rowsA.computed[p] === 1) || (atB === at && rowsB.computed[q] === 1);
      if (at !== block.position && !block.numbered.has(at) && !computed && !repeated(at, looseA)) {
        total++;
        if (looseA === looseB) same++;
      }
      if (atA === at) p++;
      if (atB === at) q++;
    }
    if (total === 0) return 'nothing-to-tell';
    return same * 2 >= total ? 'alike' : 'unlike';
  };
  // how many times each value stands in each column of the block, on the starting side
  // by the value and its column as one number (a column's position is under 16,385)
  const repeats = new Map<KeyedBlock, Map<number, number>>();
  const repeatsIn = (block: KeyedBlock) => {
    let counts = repeats.get(block);
    if (!counts) {
      counts = new Map();
      for (let i = block.a0; i <= block.a1; i++)
        for (let p = rowsA.start[i + 1]; p < rowsA.start[i + 2]; p++) {
          const key = rowsA.loose[p] * 16_385 + rowsA.at[p];
          counts.set(key, (counts.get(key) ?? 0) + 1);
        }
      repeats.set(block, counts);
    }
    const found = counts;
    return (at: number, loose: number) => (found.get(loose * 16_385 + at) ?? 0) > 1;
  };
  // how many cells of two rows hold the same, the key's, an array's output and a value repeated
  // down its column in the block aside (a status or a region every row shares tells no record
  // from another): how well a pairing keeps each row with the rest of itself
  const agreement = (i: number, j: number, block: KeyedBlock): number => {
    const repeated = repeatsIn(block);
    let same = 0;
    let p = rowsA.start[i + 1];
    const endA = rowsA.start[i + 2];
    let q = rowsB.start[j + 1];
    const endB = rowsB.start[j + 2];
    while (p < endA && q < endB) {
      const atA = rowsA.at[p];
      const atB = rowsB.at[q];
      if (atA === atB) {
        if (
          atA !== block.position &&
          !block.numbered.has(atA) &&
          rowsA.computed[p] === 0 &&
          rowsB.computed[q] === 0 &&
          rowsA.loose[p] === rowsB.loose[q] &&
          !repeated(atA, rowsA.loose[p])
        )
          same++;
        p++;
        q++;
      } else if (atA < atB) p++;
      else q++;
    }
    return same;
  };
  return byKey(
    recordsApart(
      unshifted(pairs, similarity, ROW_THRESHOLD, sameRecord),
      (i) => textKey(rowsA, i),
      (j) => textKey(rowsB, j),
    ),
    indexA,
    indexB,
    cols,
    alikeApartFromKey,
    agreement,
    choice,
  );
}

/** Fewest records a block needs before a column of it can be its key. */
const MIN_KEYED_RECORDS = 3;

/** Most rows on either side of a gap between keyed records that are paired by place (beyond it, none are). */
const MAX_GAP_PAIRING = 64;

/**
 * A block of records and the column that tells them apart: rows `a0`..`a1`
 * (0-based) of the starting sheet, whose cells in paired column `position`
 * are constants, non-empty and each unlike the others.
 */
interface KeyedBlock {
  position: number;
  a0: number;
  a1: number;
  /** the key's value (a loose signature), by its row */
  keyOfA: Map<number, number>;
  /** the row, by its key's value */
  rowOfKey: Map<number, number>;
  /** how many rows of the new sheet hold one of the keys in the same column */
  persists: number;
  /** whether every key is text (a name), not a number (which may be an input typed over) */
  text: boolean;
  /** the paired columns (positions) that are one unbroken numbering of their rows on both sides: where a row stands, not what it holds */
  numbered: ReadonlySet<number>;
  /** chosen by the person (E5): its pairing stands, however well the alignment's kept rows together */
  named?: boolean;
}

/** How a row compares with another, its key aside: unlike, alike by what they hold, or alike for want of anything to tell. */
type Likeness = 'unlike' | 'alike' | 'nothing-to-tell';

/** A column's numbers, by row (0-based): its constant cells that hold one. */
function numbersIn(index: SheetIndex, column: number): Map<number, number> {
  return scanned(index, column).numbers;
}

/** A column's constants, the rows of those that are text, and its numbers: read once per index. */
interface ColumnScan {
  constants: Map<number, number>;
  texts: Set<number>;
  numbers: Map<number, number>;
}
const scans = new WeakMap<SheetIndex, Map<number, ColumnScan>>();

function scanned(index: SheetIndex, column: number): ColumnScan {
  let byColumn = scans.get(index);
  if (!byColumn) scans.set(index, (byColumn = new Map()));
  let scan = byColumn.get(column);
  if (scan) return scan;
  scan = { constants: new Map(), texts: new Set(), numbers: new Map() };
  for (const cell of index.byCol.get(column) ?? NO_LINE) {
    if (cell.formula) continue;
    if (typeof cell.value === 'number') scan.numbers.set(cell.r - 1, cell.value);
    if (isEmptyCell(cell)) continue;
    scan.constants.set(cell.r - 1, index.loose.get(cell) ?? -1);
    if (isTextCell(cell)) scan.texts.add(cell.r - 1);
  }
  byColumn.set(column, scan);
  return scan;
}

/**
 * The values of a column that stand in runs numbering their rows: three or
 * more consecutive rows whose numbers go up or down by one (1..n, n..1). A
 * "No." column is where a row stands, renumbered when rows come and go, not
 * which record it is (the fourteenth review).
 */
function numberingIn(numbers: Map<number, number>): Set<number> {
  const out = new Set<number>();
  const rows = [...numbers.keys()].toSorted((x, y) => x - y);
  for (let i = 0; i < rows.length;) {
    let j = i;
    const step = (numbers.get(rows[i + 1]) ?? NaN) - (numbers.get(rows[i]) as number);
    if (rows[i + 1] === rows[i] + 1 && (step === 1 || step === -1))
      while (
        j + 1 < rows.length &&
        rows[j + 1] === rows[j] + 1 &&
        (numbers.get(rows[j + 1]) as number) - (numbers.get(rows[j]) as number) === step
      )
        j++;
    if (j - i + 1 >= MIN_KEYED_RECORDS)
      for (let k = i; k <= j; k++) out.add(numbers.get(rows[k]) as number);
    i = j + 1;
  }
  return out;
}

/**
 * Whether a column's numbers are one unbroken numbering of its rows (1..n or
 * n..1, consecutive rows, nothing else): a list renumbered. Two runs with a
 * gap between them (1..6, 8..20: a record deleted and the rest kept) are ids,
 * values like any other (the bar's merge-budget cases).
 */
function oneNumbering(numbers: Map<number, number>): boolean {
  if (numbers.size < MIN_KEYED_RECORDS) return false;
  const rows = [...numbers.keys()].toSorted((x, y) => x - y);
  const step = (numbers.get(rows[1]) as number) - (numbers.get(rows[0]) as number);
  if (step !== 1 && step !== -1) return false;
  for (let i = 1; i < rows.length; i++)
    if (
      rows[i] !== rows[i - 1] + 1 ||
      (numbers.get(rows[i]) as number) - (numbers.get(rows[i - 1]) as number) !== step
    )
      return false;
  return true;
}

/** A column's constants, by row (0-based), in the paired column `position`. */
function constantsIn(index: SheetIndex, column: number): ReadonlyMap<number, number> {
  return scanned(index, column).constants;
}

/**
 * The blocks of records that have a key (the thirteenth review, B and C):
 * per paired column, each run of consecutive rows holding a constant, every
 * one unlike the others, kept when at least two of its values are still in
 * that column of the new sheet (rows whose key went pair only by what else
 * they hold). Where runs of several columns overlap, the one
 * whose values persist most is the key (then the longer, then the one
 * further left): by how unique and lasting it is, not by being text.
 */
function keyedBlocks(
  indexA: SheetIndex,
  indexB: SheetIndex,
  cols: PairedLines,
  choice?: KeyChoice,
): KeyedBlock[] {
  const candidates: KeyedBlock[] = [];
  const numbered = new Set<number>();
  for (let k = 0; k < cols.a.length; k++) {
    const { constants: inA, texts } = scanned(indexA, cols.a[k]);
    if (inA.size < MIN_KEYED_RECORDS) continue;
    const inB = new Set(constantsIn(indexB, cols.b[k]).values());
    // where the column numbers its rows, on either side: never a key. Where it is one unbroken
    // numbering on both sides (1..n renumbered when rows come and go), its numbers say nothing of
    // which record a row is, so rows are not compared by it; numbers with a gap (1, 2, 3, 5, or
    // 1..6, 8..20: a row deleted, the rest kept) are values like any other
    const numbersA = numbersIn(indexA, cols.a[k]);
    const numbersB = numbersIn(indexB, cols.b[k]);
    const numberingA = numberingIn(numbersA);
    const numberingB = numberingIn(numbersB);
    if (oneNumbering(numbersA) && oneNumbering(numbersB)) numbered.add(k);
    const rows = [...inA.keys()].toSorted((x, y) => x - y);
    for (let i = 0; i < rows.length;) {
      let j = i;
      while (j + 1 < rows.length && rows[j + 1] === rows[j] + 1) j++;
      if (j - i + 1 >= MIN_KEYED_RECORDS) {
        const keyOfA = new Map<number, number>();
        const rowOfKey = new Map<number, number>();
        let unique = true;
        let text = true;
        for (let p = i; p <= j && unique; p++) {
          text &&= texts.has(rows[p]);
          const key = inA.get(rows[p]) as number;
          unique = !rowOfKey.has(key);
          keyOfA.set(rows[p], key);
          rowOfKey.set(key, rows[p]);
        }
        // a run that numbers its rows on either side is a position, not an identity
        let numbering = 0;
        let numberedB = 0;
        for (let p = i; p <= j; p++) {
          const value = numbersA.get(rows[p]);
          if (value === undefined) continue;
          if (numberingA.has(value)) numbering++;
          if (numberingB.has(value)) numberedB++;
        }
        if (numbering === j - i + 1 || numberedB >= 2) unique = false;
        if (unique) {
          let persists = 0;
          for (const key of rowOfKey.keys()) if (inB.has(key)) persists++;
          if (persists >= 2)
            candidates.push({
              position: k,
              a0: rows[i],
              a1: rows[j],
              keyOfA,
              rowOfKey,
              persists,
              text,
              numbered,
            });
        }
      }
      i = j + 1;
    }
  }
  // most lasting first; then a name before a number; then the one whose pairing keeps more of
  // the rest of each row with it; then the longer; then the one further left
  // each paired column's cells, read once for every key weighed
  const values = {
    a: new Map<number, Map<number, number>>(),
    b: new Map<number, Map<number, number>>(),
  };
  const valuesIn = (side: 'a' | 'b', k: number): Map<number, number> => {
    let found = values[side].get(k);
    if (!found) {
      found = valuesOf(side === 'a' ? indexA : indexB, cols[side][k]);
      values[side].set(k, found);
    }
    return found;
  };
  // and each new key column's rows, once for every block keyed by it
  const keyRows = new Map<number, KeyRows>();
  const keysIn = (k: number): KeyRows => {
    let found = keyRows.get(k);
    if (!found) {
      found = keyRowsOf(indexB, cols.b[k]);
      keyRows.set(k, found);
    }
    return found;
  };
  const byPairing = new Map<string, Int32Array>();
  const agreeing = new Map<KeyedBlock, number>();
  const agreementOf = (block: KeyedBlock): number => {
    let found = agreeing.get(block);
    if (found === undefined) {
      found = keyAgreement(cols, block, valuesIn, keysIn, byPairing);
      agreeing.set(block, found);
    }
    return found;
  };
  candidates.sort(
    (x, y) =>
      y.persists - x.persists ||
      Number(y.text) - Number(x.text) ||
      (x.a0 <= y.a1 && y.a0 <= x.a1 ? agreementOf(y) - agreementOf(x) : 0) ||
      y.a1 - y.a0 - (x.a1 - x.a0) ||
      x.position - y.position,
  );
  // a column the person chose comes first, its records one block, when it can key them (E5)
  const taken: KeyedBlock[] = [];
  const chosen = choice?.named === undefined ? undefined : namedBlock(choice, numbered);
  if (chosen) taken.push(chosen);
  for (const block of candidates)
    if (taken.every((other) => block.a1 < other.a0 || block.a0 > other.a1)) taken.push(block);
  return taken.toSorted((x, y) => x.a0 - y.a0);

  function namedBlock(
    found: KeyChoice,
    numberedLines: ReadonlySet<number>,
  ): KeyedBlock | undefined {
    const column = found.named as number;
    const k = column < cols.atA.length ? cols.atA[column] : -1;
    const check = k >= 0 ? keyColumnCheck(indexA, indexB, column, cols.b[k]) : undefined;
    if (!check || 'why' in check) {
      found.found.notUsed = {
        column,
        header: check ? check.header : headerAbove(indexA, column, -1),
        why: check ? check.why : 'missing',
      };
      return undefined;
    }
    const keyOfA = new Map<number, number>();
    const rowOfKey = new Map<number, number>();
    const { constants } = scanned(indexA, column);
    for (const row of check.records) {
      const key = constants.get(row) as number;
      keyOfA.set(row, key);
      rowOfKey.set(key, row);
    }
    const inB = new Set(constantsIn(indexB, cols.b[k]).values());
    let persists = 0;
    for (const key of rowOfKey.keys()) if (inB.has(key)) persists++;
    found.namedHeader = check.header;
    return {
      position: k,
      a0: check.a0,
      a1: check.a1,
      keyOfA,
      rowOfKey,
      persists,
      text: check.kind === 'text',
      numbered: numberedLines,
      named: true,
    };
  }
}

/** What the person's chosen column, or a column that could key the rows, holds: its records, or why it cannot key them. */
type KeyCheck =
  | { a0: number; a1: number; records: number[]; header: string; kind: 'text' | 'number' | 'mixed' }
  | { why: Exclude<KeyNotUsedReason, 'unmatched'>; header: string };

/**
 * Whether column `colA` of the old sheet (and its paired `colB` of the new)
 * can key the rows: each record holds a constant there, no value stands
 * twice in either version, and both versions hold something in it. The
 * records run from the first constant down to the last; a first row of only
 * text above rows holding a number is the header, not a record; a row with
 * nothing at all in it (a gap between sections) is no record either. Its
 * cost is the column's cells: rows are counted, not walked.
 */
function keyColumnCheck(
  indexA: SheetIndex,
  indexB: SheetIndex,
  colA: number,
  colB: number,
): KeyCheck {
  const { constants, texts, numbers } = scanned(indexA, colA);
  const rows = [...constants.keys()].toSorted((x, y) => x - y);
  // a column of formulas (an id built from other cells) holds no value typed for a record: what it
  // shows follows the cells it reads (the twenty-third review, minor 7)
  let formulas = 0;
  for (const cell of indexA.byCol.get(colA) ?? NO_LINE) if (cell.formula) formulas++;
  if (formulas >= MIN_KEYED_RECORDS && formulas > rows.length)
    return { why: 'formulas', header: rows.length ? (textAt(indexA, rows[0], colA) ?? '') : '' };
  if (!rows.length || !constantsIn(indexB, colB).size)
    return { why: 'missing', header: headerAbove(indexA, colA, rows[0] ?? -1) };
  const first = rows[0];
  const last = rows.at(-1) as number;
  const headed = headerRow(indexA, first, last);
  const header = headed ? (textAt(indexA, first, colA) ?? '') : headerAbove(indexA, colA, first);
  const records = headed ? rows.slice(1) : rows;
  if (!records.length) return { why: 'missing', header };
  // a row of constants with nothing in the key is a record without one: between the first record
  // and the last, or the row right after it; a row holding a formula is a total, not a record
  const lists = rowLists(indexA);
  const keyed = new Set(records);
  const from = lowerBound(lists.content, records[0]);
  for (let i = from; i < lists.content.length && lists.content[i] <= last + 1; i++) {
    const row = lists.content[i];
    if (!keyed.has(row) && !lists.formula.has(row)) return { why: 'empty', header };
  }
  let allText = true;
  let allWhole = true;
  const seen = new Set<number>();
  for (const row of records) {
    const key = constants.get(row) as number;
    if (seen.has(key)) return { why: 'repeats', header };
    seen.add(key);
    allText &&= texts.has(row);
    const n = numbers.get(row);
    // a date with no time of day is a whole number in Excel (the twenty-third review, minor 10)
    allWhole &&= n !== undefined ? Number.isInteger(n) : wholeDay(indexA, row, colA);
  }
  const seenB = new Set<number>();
  for (const key of constantsIn(indexB, colB).values()) {
    if (seenB.has(key)) return { why: 'repeats', header };
    seenB.add(key);
  }
  // a column numbering its rows (1, 2, 3, renumbered when a row comes or goes) says where a row
  // stands, not which record it is: as keyedBlocks reads it, every record's number in a run on
  // the old side, or two of them in a run on the new (the twenty-third review, must 1)
  const numbersA = numbersIn(indexA, colA);
  const numberingA = numberingIn(numbersA);
  const numberingB = numberingIn(numbersIn(indexB, colB));
  let inRunA = 0;
  let inRunB = 0;
  for (const row of records) {
    const value = numbersA.get(row);
    if (value === undefined) continue;
    if (numberingA.has(value)) inRunA++;
    if (numberingB.has(value)) inRunB++;
  }
  if (inRunA === records.length || inRunB >= 2) return { why: 'numbering', header };
  return {
    a0: records[0],
    a1: last,
    records,
    header,
    kind: allText ? 'text' : allWhole ? 'number' : 'mixed',
  };
}

/** A sheet's rows (0-based, ascending) holding anything, and those holding a cell that is not text: read once per index. */
interface RowLists {
  content: number[];
  notText: number[];
  /** rows holding a formula */
  formula: Set<number>;
}

const rowListsOf = new WeakMap<SheetIndex, RowLists>();

function rowLists(index: SheetIndex): RowLists {
  let found = rowListsOf.get(index);
  if (!found) {
    const content: number[] = [];
    const notText: number[] = [];
    const formula = new Set<number>();
    for (const [r, cells] of index.byRow) {
      const held = cells.filter((cell) => !isEmptyCell(cell));
      if (held.length) content.push(r - 1);
      if (held.some((cell) => cell.formula || !isTextCell(cell))) notText.push(r - 1);
      if (held.some((cell) => cell.formula)) formula.add(r - 1);
    }
    found = {
      content: content.toSorted((x, y) => x - y),
      notText: notText.toSorted((x, y) => x - y),
      formula,
    };
    rowListsOf.set(index, found);
  }
  return found;
}

/** The first place in an ascending list holding `value` or more. */
function lowerBound(list: number[], value: number): number {
  let low = 0;
  let high = list.length;
  while (low < high) {
    const mid = (low + high) >> 1;
    if (list[mid] < value) low = mid + 1;
    else high = mid;
  }
  return low;
}

/** How many of an ascending list lie in `lo`..`hi`. */
function countIn(list: number[], lo: number, hi: number): number {
  return lowerBound(list, hi + 1) - lowerBound(list, lo);
}

/** Whether row `first` (0-based) heads the rows down to `last`: it holds only text, and a row below holds a number. */
function headerRow(index: SheetIndex, first: number, last: number): boolean {
  const lists = rowLists(index);
  if (countIn(lists.notText, first, first) || !countIn(lists.content, first, first)) return false;
  return countIn(lists.notText, first + 1, last) > 0;
}

/** Whether a cell (row 0-based, column 1-based) holds a date with no time of day. */
function wholeDay(index: SheetIndex, row: number, column: number): boolean {
  const value = index.sheet.cells[`${row + 1}:${column}`]?.value;
  if (typeof value !== 'object' || value === null || !('date' in value)) return false;
  return /^\d{4}-\d{2}-\d{2}(?:T00:00(?::00(?:\.0+)?)?Z?)?$/.test(value.date);
}

/** A constant text cell's text, by row (0-based) and column (1-based). */
function textAt(index: SheetIndex, row: number, column: number): string | undefined {
  const cell = index.sheet.cells[`${row + 1}:${column}`];
  return cell && !cell.formula && isTextCell(cell) ? String(cell.value) : undefined;
}

/** The text just above row `first` (0-based) in a column: its heading, or '' when none. */
function headerAbove(index: SheetIndex, column: number, first: number): string {
  return first > 0 ? (textAt(index, first - 1, column) ?? '') : '';
}

/** The columns of the old sheet that could key its rows, with the new sheet's paired columns (`cols`): none for fewer than three records. */
function keyableColumns(
  indexA: SheetIndex,
  indexB: SheetIndex,
  cols: AlignPair[],
): RowKeysFound['keyable'] {
  const out: RowKeysFound['keyable'] = [];
  for (const pair of cols) {
    if (pair.a === null || pair.b === null) continue;
    if (scanned(indexA, pair.a + 1).constants.size < MIN_KEYED_RECORDS) continue;
    const check = keyColumnCheck(indexA, indexB, pair.a + 1, pair.b + 1);
    if ('why' in check || check.kind === 'mixed' || check.records.length < MIN_KEYED_RECORDS)
      continue;
    // a column that would pair no rows is no key to offer (it would be reported 'unmatched')
    const inB = new Set(constantsIn(indexB, pair.b + 1).values());
    const { constants } = scanned(indexA, pair.a + 1);
    let shared = 0;
    for (const row of check.records) if (inB.has(constants.get(row) as number)) shared++;
    if (shared < 2) continue;
    out.push({ column: pair.a + 1, header: check.header, kind: check.kind });
  }
  return out;
}

/**
 * How many cells, the key's aside, agree between each row of a block and the
 * new row holding its key: how well pairing by this key keeps each record
 * with the rest of itself. Keys that pair the same rows the same way (every
 * column of ids in a sheet of records) share one count per column.
 */
function keyAgreement(
  cols: PairedLines,
  block: KeyedBlock,
  valuesIn: (side: 'a' | 'b', k: number) => Map<number, number>,
  keysIn: (k: number) => KeyRows,
  byPairing: Map<string, Int32Array>,
): number {
  const { rowOfB, repeated } = keysIn(block.position);
  const pairs: Array<[number, number]> = [];
  for (const [a, key] of block.keyOfA) {
    const b = rowOfB.get(key);
    pairs.push([a, b === undefined || repeated.has(key) ? -1 : b]);
  }
  const pairing = pairs.map(([a, b]) => `${a}:${b}`).join(',');
  let perColumn = byPairing.get(pairing);
  if (!perColumn) {
    perColumn = new Int32Array(cols.a.length);
    for (let k = 0; k < cols.a.length; k++) {
      const [inA, inB] = [valuesIn('a', k), valuesIn('b', k)];
      // a value repeated down its column in the block tells no record from another
      const counts = new Map<number, number>();
      for (const [a] of pairs) {
        const value = inA.get(a);
        if (value !== undefined) counts.set(value, (counts.get(value) ?? 0) + 1);
      }
      for (const [a, b] of pairs) {
        if (b < 0) continue;
        const value = inA.get(a);
        if (value !== undefined && value === inB.get(b) && (counts.get(value) ?? 0) < 2)
          perColumn[k]++;
      }
    }
    byPairing.set(pairing, perColumn);
  }
  let same = 0;
  for (let k = 0; k < cols.a.length; k++)
    if (k !== block.position && !block.numbered.has(k)) same += perColumn[k];
  return same;
}

/** A new column's constants: the row holding each, and those held by more than one row. */
interface KeyRows {
  rowOfB: Map<number, number>;
  repeated: Set<number>;
}

function keyRowsOf(index: SheetIndex, column: number): KeyRows {
  const rowOfB = new Map<number, number>();
  const repeated = new Set<number>();
  for (const [row, key] of constantsIn(index, column)) {
    if (rowOfB.has(key)) repeated.add(key);
    rowOfB.set(key, row);
  }
  return { rowOfB, repeated };
}

/** Each cell of a column by its row (0-based): its loose signature. */
function valuesOf(index: SheetIndex, column: number): Map<number, number> {
  const out = new Map<number, number>();
  for (const cell of index.byCol.get(column) ?? NO_LINE)
    out.set(cell.r - 1, index.loose.get(cell) ?? -1);
  return out;
}

/** The longest run of `pairs` (ascending in a) also ascending in b. */
function ascending(pairs: Array<[number, number]>): Array<[number, number]> {
  const tails: number[] = [];
  const previous = new Int32Array(pairs.length).fill(-1);
  for (let i = 0; i < pairs.length; i++) {
    let lo = 0;
    let hi = tails.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (pairs[tails[mid]][1] < pairs[i][1]) lo = mid + 1;
      else hi = mid;
    }
    if (lo > 0) previous[i] = tails[lo - 1];
    tails[lo] = i;
  }
  const out: Array<[number, number]> = [];
  for (let i = tails.at(-1) ?? -1; i >= 0; i = previous[i]) out.push(pairs[i]);
  return out.toReversed();
}

/**
 * Rows paired by their records' keys, within each keyed block
 * (`keyedBlocks`); the alignment found otherwise stands outside them. In a
 * block, a row pairs with the one holding its key; a row whose key changed
 * pairs only with a row at its place (between the same keyed records) whose
 * key no other row holds, and only when the rest of it is still that row's
 * (`alike`). A row never pairs with one whose key belongs to another row: a
 * record that moved past others is deleted and inserted.
 */
function byKey(
  pairs: AlignPair[],
  indexA: SheetIndex,
  indexB: SheetIndex,
  cols: PairedLines,
  alike: (a: number, b: number, block: KeyedBlock) => Likeness,
  agreement: (a: number, b: number, block: KeyedBlock) => number,
  choice?: KeyChoice,
): AlignPair[] {
  if (choice) {
    choice.found.used = undefined;
    choice.found.notUsed = undefined;
    choice.found.movedBy = undefined;
    choice.found.keyedRows = undefined;
  }
  const blocks = keyedBlocks(indexA, indexB, cols, choice);
  if (!blocks.length) return pairs;
  const rowsA = indexA.sheet.rowCount;
  const rowsB = indexB.sheet.rowCount;
  // for each row of the starting sheet, the new row the alignment paired last above it and first below
  const pairedB = new Int32Array(rowsA + 1).fill(-1);
  for (const pair of pairs) if (pair.a !== null && pair.b !== null) pairedB[pair.a] = pair.b;
  const above = new Int32Array(rowsA + 1);
  for (let a = 0, last = -1; a <= rowsA; a++) {
    above[a] = last;
    if (pairedB[a] >= 0) last = pairedB[a];
  }
  const below = new Int32Array(rowsA + 1);
  for (let a = rowsA, next = rowsB; a >= 0; a--) {
    below[a] = next;
    if (pairedB[a] >= 0) next = pairedB[a];
  }
  const kinds = new Map<number, AlignPair['kind']>();
  for (const pair of pairs)
    if (pair.a !== null && pair.b !== null) kinds.set(pair.a * (rowsB + 1) + pair.b, pair.kind);
  // each block's pairs, and the rows it spans on each side; blocks in order, apart on both sides
  const spans: Array<{
    a0: number;
    a1: number;
    b0: number;
    b1: number;
    pairs: AlignPair[];
    block: KeyedBlock;
    /** whether the key paired some row otherwise than the alignment had it */
    changed: boolean;
  }> = [];
  for (const block of blocks) {
    const b0 = above[block.a0] + 1;
    const b1 = Math.min(below[block.a1], rowsB) - 1;
    const last = spans.at(-1);
    if (b1 < b0 || (last && b0 <= last.b1)) continue;
    const keysB = constantsIn(indexB, cols.b[block.position]);
    const keyed = (strict: boolean) =>
      keyedIn(
        block,
        b0,
        b1,
        keysB,
        alike,
        (a, b) => (kinds.get(a * (rowsB + 1) + b) === 'exact' ? 'exact' : 'similar'),
        (a, b) => !strict || pairedB[a] === b || (above[a] < b && b < below[a]),
      );
    // how well a reading of the block keeps each row with the rest of itself: the cells, the key
    // aside, that agree across its pairs (a pairing that only matches keys keeps nothing)
    const kept = (list: Iterable<AlignPair>): number => {
      let count = 0;
      for (const pair of list)
        if (pair.a !== null && pair.b !== null) count += agreement(pair.a, pair.b, block);
      return count;
    };
    const before = kept(
      pairs.filter(
        (pair) =>
          (pair.a !== null && pair.a >= block.a0 && pair.a <= block.a1) ||
          (pair.b !== null && pair.b >= b0 && pair.b <= b1),
      ),
    );
    // by key, rows moved where the key says; else by key only near where the alignment put each
    // row; either only where it keeps rows together at least as well as the alignment did. A
    // number moves rows only where the rest of the rows says so (keeps them together better): it
    // may be a value typed over another's (side-changed test)
    // a column the person chose pairs the rows as its keys say, however the alignment had them
    let own = keyed(false);
    if (!block.named) {
      if (own && (block.text ? kept(own) < before : kept(own) <= before)) own = keyed(true);
      if (own && kept(own) < before) own = null;
    }
    if (own) {
      const had = new Map<number, number>();
      for (const pair of pairs)
        if (pair.a !== null && pair.b !== null && pair.a >= block.a0 && pair.a <= block.a1)
          had.set(pair.a, pair.b);
      const changed = own.some(
        (pair) => pair.a !== null && pair.b !== null && had.get(pair.a) !== pair.b,
      );
      spans.push({ a0: block.a0, a1: block.a1, b0, b1, pairs: own, block, changed });
    }
  }
  if (!spans.length) return pairs;
  // the key reported: the chosen one where it paired rows, else of the blocks whose key paired
  // some row otherwise than the content did, the one of the most records
  const decided = spans.filter((span) => span.changed);
  const shown =
    spans.find((span) => span.block.named) ??
    (decided.length
      ? decided.reduce((most, span) => (span.a1 - span.a0 > most.a1 - most.a0 ? span : most))
      : undefined);
  if (choice && shown) {
    const column = cols.a[shown.block.position];
    choice.found.used = {
      column,
      header: headerRow(indexA, shown.a0, shown.a1)
        ? (textAt(indexA, shown.a0, column) ?? '')
        : headerAbove(indexA, column, shown.a0),
      named: !!shown.block.named,
    };
    if (shown.block.named) {
      choice.found.movedBy = { a: column, b: cols.b[shown.block.position] };
      choice.found.keyedRows = { a0: shown.a0, a1: shown.a1 };
    }
  }
  // the alignment's own pairs outside the blocks, each block's in its place
  const out: AlignPair[] = [];
  let next = 0;
  const flush = (pair: AlignPair | null): void => {
    for (; next < spans.length; next++) {
      const span = spans[next];
      const past =
        pair === null ||
        (pair.a !== null && pair.a > span.a1) ||
        (pair.b !== null && pair.b > span.b1);
      if (!past) return;
      for (const one of span.pairs) out.push(one);
    }
  };
  const insideA = new Uint8Array(rowsA + 1);
  const insideB = new Uint8Array(rowsB + 1);
  for (const span of spans) {
    insideA.fill(1, span.a0, span.a1 + 1);
    insideB.fill(1, span.b0, span.b1 + 1);
  }
  for (const pair of pairs) {
    flush(pair);
    if ((pair.a !== null && insideA[pair.a]) || (pair.b !== null && insideB[pair.b])) continue;
    out.push(pair);
  }
  flush(null);
  return out;
}

/** A block's pairs, its new rows `b0`..`b1`; null when its keys say nothing there. */
function keyedIn(
  block: KeyedBlock,
  b0: number,
  b1: number,
  inB: ReadonlyMap<number, number>,
  alike: (a: number, b: number, block: KeyedBlock) => Likeness,
  kindOf: (a: number, b: number) => 'exact' | 'similar',
  atItsPlace: (a: number, b: number) => boolean,
): AlignPair[] | null {
  const { a0, a1 } = block;
  // a key two new rows hold tells neither apart: both are paired by place
  const holders = new Map<number, number>();
  for (const [b, key] of inB) if (b >= b0 && b <= b1) holders.set(key, (holders.get(key) ?? 0) + 1);
  const keyed: Array<[number, number]> = [];
  const claimed = new Set<number>();
  const keyedB = new Set<number>();
  for (const [b, key] of inB) {
    if (b < b0 || b > b1 || holders.get(key) !== 1) continue;
    const a = block.rowOfKey.get(key);
    if (a === undefined) continue;
    // a key that moves a row from where the alignment put it counts when it is a name, or the rest
    // of the row agrees: a number with nothing beside it to say so is as likely a value typed over
    // another's (side-changed test)
    if (!atItsPlace(a, b) && !block.text && alike(a, b, block) !== 'alike') continue;
    claimed.add(a);
    keyedB.add(b);
    keyed.push([a, b]);
  }
  if (!keyed.length) return null;
  keyed.sort(([x], [y]) => x - y);
  const anchors = ascending(keyed);
  const out: AlignPair[] = [];
  let lastA = a0 - 1;
  let lastB = b0 - 1;
  const gap = (untilA: number, untilB: number): void => {
    // rows whose key another row holds go; the rest pair by place when the rest of the row is
    // still that row's
    const freeA: number[] = [];
    for (let a = lastA + 1; a < untilA; a++) if (!claimed.has(a)) freeA.push(a);
    const freeB: number[] = [];
    for (let b = lastB + 1; b < untilB; b++) if (!keyedB.has(b)) freeB.push(b);
    const placed =
      freeA.length <= MAX_GAP_PAIRING && freeB.length <= MAX_GAP_PAIRING
        ? inOrder(freeA, freeB, (a, b) => alike(a, b, block) !== 'unlike')
        : [];
    // every row of the gap in order on each side, the pairs among them
    let a = lastA + 1;
    let b = lastB + 1;
    for (const [pa, pb] of [...placed, [untilA, untilB] as [number, number]]) {
      for (; a < pa; a++) out.push({ a, b: null, kind: 'deleted' });
      for (; b < pb; b++) out.push({ a: null, b, kind: 'inserted' });
      if (pa < untilA) out.push({ a: pa, b: pb, kind: 'similar' });
      a = pa + 1;
      b = pb + 1;
    }
  };
  for (const [a, b] of anchors) {
    gap(a, b);
    out.push({ a, b, kind: kindOf(a, b) });
    lastA = a;
    lastB = b;
  }
  gap(a1 + 1, b1 + 1);
  return out;
}

/** The most pairs of `as` and `bs`, each in order, that `alike` allows. */
function inOrder(
  as: number[],
  bs: number[],
  alike: (a: number, b: number) => boolean,
): Array<[number, number]> {
  if (!as.length || !bs.length) return [];
  const width = bs.length + 1;
  const best = new Int32Array((as.length + 1) * width);
  const ok = (i: number, j: number) => alike(as[i], bs[j]);
  const matches = new Uint8Array(as.length * bs.length);
  for (let i = 0; i < as.length; i++)
    for (let j = 0; j < bs.length; j++) matches[i * bs.length + j] = ok(i, j) ? 1 : 0;
  for (let i = as.length - 1; i >= 0; i--)
    for (let j = bs.length - 1; j >= 0; j--)
      best[i * width + j] = Math.max(
        best[(i + 1) * width + j],
        best[i * width + j + 1],
        matches[i * bs.length + j] ? 1 + best[(i + 1) * width + j + 1] : 0,
      );
  const out: Array<[number, number]> = [];
  for (let i = 0, j = 0; i < as.length && j < bs.length;) {
    if (matches[i * bs.length + j] && best[i * width + j] === 1 + best[(i + 1) * width + j + 1]) {
      out.push([as[i], bs[j]]);
      i++;
      j++;
    } else if (best[(i + 1) * width + j] >= best[i * width + j + 1]) i++;
    else j++;
  }
  return out;
}

/** The 1-based positions paired on both sides. */
export function pairedPositions(pairs: AlignPair[]): Array<[number, number]> {
  const out: Array<[number, number]> = [];
  for (const pair of pairs)
    if (pair.a !== null && pair.b !== null) out.push([pair.a + 1, pair.b + 1]);
  return out;
}

/**
 * Align the rows and columns of an old and a new sheet. `renames` maps
 * lower-cased old sheet names to new names, so a formula pointing at a renamed
 * sheet still matches its counterpart. `budget` is the comparison's work
 * budget, shared with its other sheets; a fresh one when not given.
 */
/**
 * For tests only: a pairing of rows to put in place of the one found, to show
 * what a wrong pairing does (record-check.ts finds an edit laid on the wrong
 * record; the self-check, which shares the pairing, does not). Unset in use.
 */
export const alignmentForTests: {
  rows?: (sheetA: SheetModel, sheetB: SheetModel, rows: AlignPair[]) => AlignPair[];
} = {};

export function alignSheets(
  sheetA: SheetModel,
  sheetB: SheetModel,
  renames?: Map<string, string>,
  budget: AlignBudget = new AlignBudget(),
  /** the rows' pairing, decided already (a reading chosen in a conflict): only the columns are aligned */
  givenRows?: AlignPair[],
  /** the column (1-based, of `sheetA`) the person chose to match the rows by (E5) */
  rowKey?: number,
): SheetAlignment {
  const alias: SheetAlias =
    renames && renames.size ? (name) => renames.get(name.toLowerCase()) ?? name : undefined;
  const ids = new Interner();
  const indexA = indexSheet(sheetA, ids, alias);
  const indexB = indexSheet(sheetB, ids);
  const coarse = { rows: false, cols: false };
  // whether an alignment had to pair some of its gaps by position
  const tracked = (axis: 'rows' | 'cols', align: () => AlignPair[]): AlignPair[] => {
    const before = budget.coarseGaps;
    const pairs = align();
    if (budget.coarseGaps > before) coarse[axis] = true;
    return pairs;
  };
  const pairedRows = (pairs: AlignPair[]): PairedLines =>
    pairedLines(pairs, sheetA.rowCount, sheetB.rowCount);
  const pairedCols = (pairs: AlignPair[]): PairedLines =>
    pairedLines(pairs, sheetA.colCount, sheetB.colCount);
  if (givenRows) {
    const cols = tracked('cols', () => alignColumns(indexA, indexB, pairedRows(givenRows), budget));
    return coarse.cols ? { rows: givenRows, cols, coarse } : { rows: givenRows, cols };
  }
  let cols = tracked('cols', () => alignColumns(indexA, indexB, null, budget));
  const choice: KeyChoice = { named: rowKey, found: { keyable: [] } };
  let rows = tracked('rows', () => alignRows(indexA, indexB, pairedCols(cols), budget, choice));
  cols = tracked('cols', () => alignColumns(indexA, indexB, pairedRows(rows), budget));
  rows = tracked('rows', () => alignRows(indexA, indexB, pairedCols(cols), budget, choice));
  const lineOf = { rows: (cell: CellModel) => cell.r - 1, cols: (cell: CellModel) => cell.c - 1 };
  const keptRows = emptiedAtEnd(rows, cols, sheetA, lineOf.rows, lineOf.cols);
  const keptCols = emptiedAtEnd(cols, rows, sheetA, lineOf.cols, lineOf.rows, (a, b) =>
    widthStayed(sheetA, sheetB, a + 1, b + 1),
  );
  rows = emptyKeptAtEnd(keptRows, sheetA.rowCount, (line) => lineHolds(sheetA, 'row', line));
  cols = emptyKeptAtEnd(keptCols, sheetA.colCount, (line) => lineHolds(sheetA, 'col', line));
  if (alignmentForTests.rows) rows = alignmentForTests.rows(sheetA, sheetB, rows);
  // a chosen column that could key the rows but paired none: no value of it is in both versions
  if (rowKey !== undefined && !choice.found.used && !choice.found.notUsed)
    choice.found.notUsed = {
      column: rowKey,
      header: choice.namedHeader ?? '',
      why: 'unmatched',
    };
  const keys: RowKeysFound = { ...choice.found, keyable: keyableColumns(indexA, indexB, cols) };
  if (coarse.rows || coarse.cols) return { rows, cols, coarse, keys };
  // the person's key says which record each of its rows is: no other reading of them is asked
  const keyed = keys.keyedRows;
  const disputes = rowDisputes(rows, rowLook(indexA, indexB, cols)).filter(
    (dispute) => !keyed || dispute.rows.every((row) => row - 1 < keyed.a0 || row - 1 > keyed.a1),
  );
  return disputes.length ? { rows, cols, disputes, keys } : { rows, cols, keys };
}

/** The two sheets' rows as the readings compare them: cells by loose signature over the paired columns. */
function rowLook(indexA: SheetIndex, indexB: SheetIndex, cols: AlignPair[]): RowLook {
  const paired = cols.flatMap((pair) =>
    pair.a !== null && pair.b !== null ? [[pair.a + 1, pair.b + 1] as const] : [],
  );
  const at = (index: SheetIndex, row: number, col: number): number | undefined => {
    const cell = index.sheet.cells[`${row + 1}:${col}`];
    return cell && !isEmptyCell(cell) ? index.loose.get(cell) : undefined;
  };
  // each paired column's names: text constants no other row of the column holds
  const namesIn = (index: SheetIndex, col: number): Map<number, number> => {
    const rowOf = new Map<number, number>();
    const repeated = new Set<number>();
    for (const cell of index.byCol.get(col) ?? NO_LINE) {
      if (cell.formula || !isTextCell(cell)) continue;
      const name = index.loose.get(cell);
      if (name === undefined) continue;
      if (rowOf.has(name)) repeated.add(name);
      rowOf.set(name, cell.r - 1);
    }
    const out = new Map<number, number>();
    for (const [name, row] of rowOf) if (!repeated.has(name)) out.set(row, name);
    return out;
  };
  // what a cell is, values aside: empty, a formula of its shape, or a constant of its kind
  const kind = (index: SheetIndex, row: number, col: number): string => {
    const cell = index.sheet.cells[`${row + 1}:${col}`];
    if (!cell || isEmptyCell(cell)) return '';
    if (cell.formula) return `F${index.loose.get(cell)}`;
    return isTextCell(cell) ? 'T' : `V${typeof cell.value}`;
  };
  return {
    differing: (a, b) =>
      paired.flatMap(([colA, colB], k) => (at(indexA, a, colA) !== at(indexB, b, colB) ? [k] : [])),
    retyped: (a, b) =>
      paired.every(([colA, colB]) => kind(indexA, a, colA) === kind(indexB, b, colB)),
    names: paired.map(([colA, colB]) => ({ a: namesIn(indexA, colA), b: namesIn(indexB, colB) })),
  };
}

/**
 * The old sheet's empty lines past the last line both versions share, kept
 * at their positions rather than deleted: the new sheet ends sooner only
 * because its size is counted from its cells, and an empty line is not
 * deleted with the line after it (58325_db.xlsx: an empty first row above
 * the only cell's row, that row deleted). As `pastTheEnd` has them for the
 * comparison, so the axis maps and the merge plan move what lies below by
 * the lines deleted, not by every line the old sheet had. A kept line's new
 * position may lie past the new sheet's end, as `emptiedAtEnd`'s do; the
 * new sheet's own lines stay as the alignment has them, and nothing is
 * paired past the old sheet's end.
 */
function emptyKeptAtEnd(
  pairs: AlignPair[],
  lengthA: number,
  holdsA: (line: number) => boolean,
): AlignPair[] {
  let endA = -1;
  let endB = -1;
  for (const pair of pairs)
    if (pair.a !== null && pair.b !== null && pair.a > endA) {
      endA = pair.a;
      endB = pair.b;
    }
  const emptied = pairs.some(
    (pair) => pair.b === null && pair.a !== null && pair.a > endA && !holdsA(1 + pair.a),
  );
  if (!emptied) return pairs;
  const inside = pairs.filter((pair) =>
    pair.a === null ? pair.b <= endB : pair.b !== null || pair.a <= endA,
  );
  const newLines: number[] = [];
  for (const pair of pairs) if (pair.a === null && pair.b > endB) newLines.push(pair.b);
  const isNew = new Set(newLines);
  const tail: AlignPair[] = [];
  let b = endB + 1;
  for (let a = endA + 1; a < lengthA; a++) {
    if (holdsA(1 + a)) {
      tail.push({ a, b: null, kind: 'deleted' });
      continue;
    }
    // the new lines before this one's position come first, as inserted
    while (isNew.has(b)) tail.push({ a: null, b: b++, kind: 'inserted' });
    tail.push({ a, b: b++, kind: 'similar' });
  }
  for (const line of newLines) if (line >= b) tail.push({ a: null, b: line, kind: 'inserted' });
  return [...inside, ...tail];
}

/**
 * The old sheet's last lines that the new one lacks only because the other
 * axis's deletions took every cell they had (a row deleted that held the only
 * cell of the last column), paired with the positions they keep past the new
 * sheet's end. A sheet's size is counted from its cells, so such a line looks
 * deleted, but nothing deleted it: a cell typed into it on another version
 * is not an edit of a deleted line, and what lies past it does not move.
 */
function emptiedAtEnd(
  pairs: AlignPair[],
  across: AlignPair[],
  sheetA: SheetModel,
  along: (cell: CellModel) => number,
  acrossOf: (cell: CellModel) => number,
  /** whether the old line `a` is still the new one's `b` by what the cells do not show (a column's width) */
  stayed?: (a: number, b: number) => boolean,
): AlignPair[] {
  let lastA = -1;
  let lastB = -1;
  for (const pair of pairs) {
    if (pair.b !== null && pair.b > lastB) {
      // a line of the new sheet past the last paired one: it has lines of its own there
      if (pair.a === null) return pairs;
      lastB = pair.b;
    }
    if (pair.a !== null && pair.b !== null && pair.a > lastA) lastA = pair.a;
  }
  const tail = pairs.filter((pair) => pair.a !== null && pair.a > lastA && pair.b === null);
  if (!tail.length) return pairs;
  // only deletions with a kept line after them: one at the end may be cells cleared there,
  // and a row and a column that vanished together at the end are not taken as emptying each other
  let lastKept = -1;
  for (const pair of across)
    if (pair.a !== null && pair.b !== null) lastKept = Math.max(lastKept, pair.a);
  const deleted = new Set<number>();
  for (const pair of across)
    if (pair.a !== null && pair.b === null && pair.a < lastKept) deleted.add(pair.a);
  const tailLines = new Set(tail.map((pair) => pair.a));
  const keptInPlace = (): AlignPair[] =>
    pairs.map((pair) =>
      pair.a !== null && tailLines.has(pair.a)
        ? { a: pair.a, b: lastB + (pair.a - lastA), kind: 'similar' as const }
        : pair,
    );
  // nothing kept across to tell (the other axis's deletions took every cell): the lines still
  // where they were by what the cells do not show are emptied, not deleted
  if (!deleted.size)
    return stayed &&
      tail.every((pair) => stayed(pair.a as number, lastB + ((pair.a as number) - lastA)))
      ? keptInPlace()
      : pairs;
  for (const cell of cellList(sheetA))
    if (tailLines.has(along(cell)) && !isEmptyCell(cell) && !deleted.has(acrossOf(cell)))
      return pairs;
  return keptInPlace();
}

/**
 * Whether column `a` of the old sheet is still column `b` of the new one by
 * its width: the new one has the old width there, and a deletion would have
 * moved another width into it (the next column's differs). Columns 1-based.
 */
function widthStayed(sheetA: SheetModel, sheetB: SheetModel, a: number, b: number): boolean {
  const asWritten = bothRead(sheetA, sheetB);
  const width = widthAt(sheetA, a, asWritten);
  return (
    width !== undefined &&
    widthAt(sheetB, b, asWritten) === width &&
    widthAt(sheetA, a + 1, asWritten) !== width
  );
}

/** An alignment with where the data both versions share ends (`pastTheEnd`). */
export interface EndedPairs {
  pairs: AlignPair[];
  /** the last line, 0-based, of each version that the other has too; -1 when none */
  endA: number;
  endB: number;
}

/**
 * Which lines two versions of a sheet have past the end of their data (the
 * tenth review, must 5): one answer for the comparison and the merge. After
 * the last line both share, an empty line is not a line, inserted or
 * deleted: the empty lines of the two versions are paired in order, the
 * positions past a version's own end too (it has no cells there), as
 * AxisMap moves them (`axisMapFrom`). A line that holds something
 * (`lineHolds`) stays as the alignment has it, added at the end or removed
 * from it, as the merge takes it (merge-axis.ts, appended lines). Inside the
 * data nothing changes: an empty line inserted there moves what comes after it.
 */
export function pastTheEnd(
  pairs: AlignPair[],
  lengthA: number,
  lengthB: number,
  holdsA: (line: number) => boolean,
  holdsB: (line: number) => boolean,
): EndedPairs {
  let endA = -1;
  let endB = -1;
  for (const pair of pairs)
    if (pair.a !== null && pair.b !== null && pair.a > endA) {
      endA = pair.a;
      endB = pair.b;
    }
  const inside = pairs.filter((pair) =>
    pair.a === null ? pair.b <= endB : pair.b !== null || pair.a <= endA,
  );
  const tail: AlignPair[] = [];
  let a = endA + 1;
  let b = endB + 1;
  while (a < lengthA || b < lengthB) {
    if (a < lengthA && holdsA(1 + a)) tail.push({ a: a++, b: null, kind: 'deleted' });
    else if (b < lengthB && holdsB(1 + b)) tail.push({ a: null, b: b++, kind: 'inserted' });
    else tail.push({ a: a++, b: b++, kind: 'similar' });
  }
  return { pairs: [...inside, ...tail], endA, endB };
}

/**
 * An AxisMap (old position -> new position) from an alignment. A position
 * past the old last line moves as that line did, less the old lines deleted
 * after it: lines the new version has past the old end were typed into empty
 * lines, not inserted above the ones beyond (a cell typed below the data
 * does not move a rule on an empty row further down).
 */
export function axisMapFrom(pairs: AlignPair[], oldLength: number, newLength: number): AxisMap {
  const map = Array.from({ length: oldLength + 1 }, () => 0);
  let last: { a: number; b: number } | undefined;
  for (const pair of pairs)
    if (pair.a !== null && pair.b !== null) {
      map[pair.a + 1] = pair.b + 1;
      if (!last || pair.a > last.a) last = { a: pair.a, b: pair.b };
    }
  // an empty old sheet has nothing to move: cells typed into it move nothing past them
  if (!last) return new AxisMap(map, oldLength ? newLength - oldLength : 0);
  return new AxisMap(map, last.b - last.a - (oldLength - 1 - last.a));
}

/** How alike two sheets are, from 0 to 1: shared cells by formula shape or value. */
export function sheetSimilarity(sheetA: SheetModel, sheetB: SheetModel): number {
  return bagSimilarity(
    cellList(sheetA).map((cell) => looseSignature(cell)),
    cellList(sheetB).map((cell) => looseSignature(cell)),
  );
}

/**
 * A sheet's cells as a bag for `sortedBagSimilarity`: the loose signature of
 * each (formula shape or value) as a number, the same number for the same
 * signature across the sheets sharing `ids`, sorted. Built once per sheet,
 * so comparing every unmatched old sheet with every unmatched new one costs
 * their cells, not their formulas parsed again for each pair.
 */
function sheetBag(sheet: SheetModel, ids: Map<string, number>): Int32Array {
  const cells = cellList(sheet);
  const bag = new Int32Array(cells.length);
  cells.forEach((cell, k) => {
    const signature = looseSignature(cell);
    let id = ids.get(signature);
    if (id === undefined) {
      id = ids.size;
      ids.set(signature, id);
    }
    bag[k] = id;
  });
  return bag.toSorted();
}

/** Match sheets old -> new: by exact name, then by content similarity (rename). */
export function matchSheets(a: WorkbookModel, b: WorkbookModel): WorkbookMatch {
  const pairs: SheetPair[] = [];
  const usedB = new Set<number>();
  const unmatchedA: number[] = [];
  // each new sheet's index under its name, first come first served as with a search in order
  const byName = new Map<string, number[]>();
  b.sheets.forEach((sheet, j) => {
    const list = byName.get(sheet.name);
    if (list) list.push(j);
    else byName.set(sheet.name, [j]);
  });
  a.sheets.forEach((sheet, i) => {
    const j = byName.get(sheet.name)?.shift();
    if (j !== undefined) {
      pairs.push({ a: i, b: j });
      usedB.add(j);
    } else unmatchedA.push(i);
  });
  const unmatchedB = b.sheets.map((_, j) => j).filter((j) => !usedB.has(j));
  const candidates: Array<{ i: number; j: number; similarity: number }> = [];
  if (unmatchedA.length && unmatchedB.length) {
    const ids = new Map<string, number>();
    const bagsA = new Map(unmatchedA.map((i) => [i, sheetBag(a.sheets[i], ids)]));
    const bagsB = new Map(unmatchedB.map((j) => [j, sheetBag(b.sheets[j], ids)]));
    for (const [i, bagA] of bagsA) {
      for (const [j, bagB] of bagsB)
        candidates.push({ i, j, similarity: sortedBagSimilarity(bagA, bagB) });
    }
  }
  candidates.sort((x, y) => y.similarity - x.similarity);
  const renamedA = new Set<number>();
  for (const { i, j, similarity } of candidates) {
    if (similarity < RENAME_SIMILARITY || renamedA.has(i) || usedB.has(j)) continue;
    pairs.push({ a: i, b: j });
    renamedA.add(i);
    usedB.add(j);
  }
  for (const i of unmatchedA) if (!renamedA.has(i)) pairs.push({ a: i, b: null });
  for (const j of unmatchedB) if (!usedB.has(j)) pairs.push({ a: null, b: j });
  return { pairs };
}
