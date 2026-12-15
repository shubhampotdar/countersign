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
import { AxisMap, lineShapeSignature, relativeSignature, shapeSignature } from './formula';
import { bothRead, widthAt } from './column-widths';
import { isTextCell } from './labels';
import {
  isEmptyCell,
  lineHolds,
  type CellModel,
  type SheetModel,
  type WorkbookModel,
} from './types';
import { valueToString } from './values';

export interface SheetAlignment {
  /** 0-based indices: row = index + 1 */
  rows: AlignPair[];
  cols: AlignPair[];
  /**
   * Set when the work budget ran out and some rows or columns were paired by
   * position instead of by content: the alignment is coarser than usual.
   */
  coarse?: { rows: boolean; cols: boolean };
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
  };
  // in reading order, so the first text cell of a row or column is its label
  const cells = Object.values(sheet.cells);
  cells.sort((x, y) => x.r - y.r || x.c - y.c);
  const spilled = spilledCells(cells);
  for (const cell of cells) {
    const from = spilled.get(cell);
    // a cell an array formula spills into holds its output: it is that formula's, where it is in it
    const strong = from
      ? `A${cell.r - from.r},${cell.c - from.c}${strongSignature(from, sheet.name, alias)}`
      : strongSignature(cell, sheet.name, alias);
    const loose = from
      ? `A${cell.r - from.r},${cell.c - from.c}${pairingSignature(from)}`
      : pairingSignature(cell);
    index.strong.set(cell, ids.id(strong));
    index.loose.set(cell, ids.id(loose));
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
  text: Uint8Array;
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
    text: new Uint8Array(count),
  };
  const { at, loose, text } = cells;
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
        text[p] = text[p - 1];
      }
      at[p] = position;
      loose[p] = index.loose.get(cell) ?? missing;
      text[p] = isTextCell(cell) ? 1 : 0;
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
  const similarity = (i: number, j: number): number => {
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
    while (p < endA || q < endB) {
      const atA = p < endA ? rowsA.at[p] : Infinity;
      const atB = q < endB ? rowsB.at[q] : Infinity;
      if (atA !== atB) sameColumns = false;
      const looseA = atA <= atB ? rowsA.loose[p] : missing;
      const looseB = atB <= atA ? rowsB.loose[q] : missing;
      const text = (atA <= atB && rowsA.text[p] === 1) || (atB <= atA && rowsB.text[q] === 1);
      const weight = text ? ROW_TEXT_WEIGHT : 1;
      total += weight;
      if (looseA === looseB) same += weight;
      else differing++;
      if (atA <= atB) p++;
      if (atB <= atA) q++;
    }
    // another label and more changed besides: another record, one deleted and one put in its place,
    // not one edited (a label alone changed is one record renamed)
    const [labelA, labelB] = [indexA.rowLabels.get(i + 1), indexB.rowLabels.get(j + 1)];
    if (labelA !== undefined && labelB !== undefined && labelA !== labelB && differing > 1)
      return 0;
    const alike = labelBoost(
      total === 0 ? 1 : same / total,
      indexA.rowLabels.get(i + 1),
      indexB.rowLabels.get(j + 1),
      indexA.loneConstantInRow.get(i + 1),
      indexB.loneConstantInRow.get(j + 1),
    );
    return sameColumns && formulasA.has(i + 1) && formulasB.has(j + 1)
      ? Math.max(alike, sameColumnsLine(ROW_EQUAL_GAP_THRESHOLD))
      : alike;
  };
  const pairs = alignSequences(rowSignatures(indexA, columnA), rowSignatures(indexB, columnB), {
    similarity,
    // each cell is looked up on both sides
    weightA: lineWeight(indexA.byRow, 2),
    weightB: lineWeight(indexB.byRow, 2),
    budget,
    threshold: ROW_THRESHOLD,
    equalGapThreshold: ROW_EQUAL_GAP_THRESHOLD,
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
  return recordsApart(
    unshifted(pairs, similarity, ROW_THRESHOLD, sameRecord),
    (i) => textKey(rowsA, i),
    (j) => textKey(rowsB, j),
  );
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
export function alignSheets(
  sheetA: SheetModel,
  sheetB: SheetModel,
  renames?: Map<string, string>,
  budget: AlignBudget = new AlignBudget(),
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
  let cols = tracked('cols', () => alignColumns(indexA, indexB, null, budget));
  let rows = tracked('rows', () => alignRows(indexA, indexB, pairedCols(cols), budget));
  cols = tracked('cols', () => alignColumns(indexA, indexB, pairedRows(rows), budget));
  rows = tracked('rows', () => alignRows(indexA, indexB, pairedCols(cols), budget));
  const lineOf = { rows: (cell: CellModel) => cell.r - 1, cols: (cell: CellModel) => cell.c - 1 };
  const keptRows = emptiedAtEnd(rows, cols, sheetA, lineOf.rows, lineOf.cols);
  const keptCols = emptiedAtEnd(cols, rows, sheetA, lineOf.cols, lineOf.rows, (a, b) =>
    widthStayed(sheetA, sheetB, a + 1, b + 1),
  );
  rows = emptyKeptAtEnd(keptRows, sheetA.rowCount, (line) => lineHolds(sheetA, 'row', line));
  cols = emptyKeptAtEnd(keptCols, sheetA.colCount, (line) => lineHolds(sheetA, 'col', line));
  return coarse.rows || coarse.cols ? { rows, cols, coarse } : { rows, cols };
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
  for (const cell of Object.values(sheetA.cells))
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
    Object.values(sheetA.cells).map((cell) => looseSignature(cell)),
    Object.values(sheetB.cells).map((cell) => looseSignature(cell)),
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
  const cells = Object.values(sheet.cells);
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
