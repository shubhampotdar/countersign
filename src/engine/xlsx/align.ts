/**
 * Which sheet, row and column of one workbook is which in another.
 *
 * - Sheets are matched by name, then by content similarity (renames).
 * - Rows and columns are aligned with the generic aligner (common/align.ts):
 *   exact anchors are rows (columns) whose cells have identical relative
 *   formula signatures; the gaps between them are paired by similarity, with
 *   a boost for rows that keep their label. Columns are aligned on the rows
 *   aligned so far and the other way round, twice.
 */
import { alignSequences, bagSimilarity, type AlignPair } from '../common/align';
import { AxisMap, relativeSignature, shapeSignature } from './formula';
import { isTextCell } from './labels';
import { cellKey, type CellModel, type SheetModel, type WorkbookModel } from './types';
import { valueToString } from './values';

export interface SheetAlignment {
  /** 0-based indices: row = index + 1 */
  rows: AlignPair[];
  cols: AlignPair[];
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
 * Similarity granted to two rows holding a single text cell in the same
 * place (a title or a note): enough to pair them, less than a shared label.
 */
const SAME_LONE_TEXT_SIMILARITY = 0.5;

/** Joins the cell signatures of a row or column into one signature. */
const SIGNATURE_SEPARATOR = '\u0001';

/** Maps a referenced sheet name to the name it is compared under (for renamed sheets). */
type SheetAlias = ((name: string) => string) | undefined;

function strongSignature(cell: CellModel, alias?: SheetAlias): string {
  if (cell.formula) return 'F' + relativeSignature(cell.formula, cell.r, cell.c, alias);
  return 'V' + valueToString(cell.value);
}

function looseSignature(cell: CellModel, alias?: SheetAlias): string {
  if (cell.formula) return 'F' + shapeSignature(cell.formula, alias);
  return 'V' + valueToString(cell.value);
}

/**
 * Per-sheet lookups computed once per comparison: signatures of every cell
 * (formula signatures are the expensive part), cells by row and column, and
 * the label of each row and column.
 */
interface SheetIndex {
  sheet: SheetModel;
  strong: Map<string, string>;
  loose: Map<string, string>;
  byRow: Map<number, CellModel[]>;
  byCol: Map<number, CellModel[]>;
  /** first text constant in each row / column (its label) */
  rowLabels: Map<number, string>;
  colLabels: Map<number, string>;
  /** rows / columns holding exactly one cell, a text constant (titles, notes): its position on the other axis */
  loneTextInRow: Map<number, number>;
  loneTextInCol: Map<number, number>;
}

function pushTo<K, V>(map: Map<K, V[]>, key: K, value: V): void {
  const list = map.get(key);
  if (list) list.push(value);
  else map.set(key, [value]);
}

function indexSheet(sheet: SheetModel, alias?: SheetAlias): SheetIndex {
  const index: SheetIndex = {
    sheet,
    strong: new Map(),
    loose: new Map(),
    byRow: new Map(),
    byCol: new Map(),
    rowLabels: new Map(),
    colLabels: new Map(),
    loneTextInRow: new Map(),
    loneTextInCol: new Map(),
  };
  // in reading order, so the first text cell of a row or column is its label
  const cells = Object.values(sheet.cells);
  cells.sort((x, y) => x.r - y.r || x.c - y.c);
  for (const cell of cells) {
    const key = cellKey(cell.r, cell.c);
    index.strong.set(key, strongSignature(cell, alias));
    index.loose.set(key, looseSignature(cell, alias));
    pushTo(index.byRow, cell.r, cell);
    pushTo(index.byCol, cell.c, cell);
    const text = isTextCell(cell) ? String(cell.value).trim() : '';
    if (text) {
      if (!index.rowLabels.has(cell.r)) index.rowLabels.set(cell.r, text);
      if (!index.colLabels.has(cell.c)) index.colLabels.set(cell.c, text);
    }
  }
  for (const [r, list] of index.byRow)
    if (list.length === 1 && isTextCell(list[0])) index.loneTextInRow.set(r, list[0].c);
  for (const [c, list] of index.byCol)
    if (list.length === 1 && isTextCell(list[0])) index.loneTextInCol.set(c, list[0].r);
  return index;
}

/**
 * Inside a gap between exact matches, two rows (or columns) with the same
 * label are the same row even if every formula in it changed (a growth
 * formula rewritten across 120 months is a formula change, not a deleted and
 * an inserted row). A title or note that is the only cell of its row pairs
 * with one in the same place.
 */
function labelBoost(
  similarity: number,
  labelA: string | undefined,
  labelB: string | undefined,
  loneTextA: number | undefined,
  loneTextB: number | undefined,
): number {
  if (labelA && labelA === labelB) return Math.max(similarity, SAME_LABEL_SIMILARITY);
  if (loneTextA !== undefined && loneTextA === loneTextB)
    return Math.max(similarity, SAME_LONE_TEXT_SIMILARITY);
  return similarity;
}

function rangeInclusive(from: number, to: number): number[] {
  const out: number[] = [];
  for (let i = from; i <= to; i++) out.push(i);
  return out;
}

/** Per column of one sheet: its exact signature over `rows`, and its bags of formula shapes and values. */
function columnProfiles(
  index: SheetIndex,
  rows: number[],
): { signatures: string[]; shapes: string[][]; values: string[][] } {
  const signatures: string[] = [];
  const shapes: string[][] = [];
  const values: string[][] = [];
  for (let c = 1; c <= index.sheet.colCount; c++) {
    signatures.push(
      rows.map((r) => index.strong.get(cellKey(r, c)) ?? '').join(SIGNATURE_SEPARATOR),
    );
    const cells = index.byCol.get(c) ?? [];
    shapes.push(cells.map((cell) => index.loose.get(cellKey(cell.r, cell.c)) ?? ''));
    values.push(cells.map((cell) => valueToString(cell.value)));
  }
  return { signatures, shapes, values };
}

/** Align columns, comparing them over the row pairs found so far (all rows the first time). */
function alignColumns(
  indexA: SheetIndex,
  indexB: SheetIndex,
  rowPairs: Array<[number, number]> | null,
): AlignPair[] {
  const rowsA = rowPairs
    ? rowPairs.map(([rowA]) => rowA)
    : rangeInclusive(1, indexA.sheet.rowCount);
  const rowsB = rowPairs
    ? rowPairs.map(([, rowB]) => rowB)
    : rangeInclusive(1, indexB.sheet.rowCount);
  const profileA = columnProfiles(indexA, rowsA);
  const profileB = columnProfiles(indexB, rowsB);
  return alignSequences(profileA.signatures, profileB.signatures, {
    similarity: (i, j) =>
      labelBoost(
        COLUMN_SHAPE_WEIGHT * bagSimilarity(profileA.shapes[i], profileB.shapes[j]) +
          COLUMN_VALUE_WEIGHT * bagSimilarity(profileA.values[i], profileB.values[j]),
        indexA.colLabels.get(i + 1),
        indexB.colLabels.get(j + 1),
        indexA.loneTextInCol.get(i + 1),
        indexB.loneTextInCol.get(j + 1),
      ),
    threshold: COLUMN_THRESHOLD,
    equalGapThreshold: COLUMN_EQUAL_GAP_THRESHOLD,
  });
}

/** Align rows, comparing them over the column pairs found so far. */
function alignRows(
  indexA: SheetIndex,
  indexB: SheetIndex,
  colPairs: Array<[number, number]>,
): AlignPair[] {
  const signaturesA: string[] = [];
  const signaturesB: string[] = [];
  for (let r = 1; r <= indexA.sheet.rowCount; r++) {
    signaturesA.push(
      colPairs.map(([ca]) => indexA.strong.get(cellKey(r, ca)) ?? '').join(SIGNATURE_SEPARATOR),
    );
  }
  for (let r = 1; r <= indexB.sheet.rowCount; r++) {
    signaturesB.push(
      colPairs.map(([, cb]) => indexB.strong.get(cellKey(r, cb)) ?? '').join(SIGNATURE_SEPARATOR),
    );
  }
  const similarity = (i: number, j: number): number => {
    let total = 0;
    let same = 0;
    for (const [ca, cb] of colPairs) {
      const keyA = cellKey(i + 1, ca);
      const keyB = cellKey(j + 1, cb);
      const cellA = indexA.sheet.cells[keyA];
      const cellB = indexB.sheet.cells[keyB];
      if (!cellA && !cellB) continue;
      const weight = isTextCell(cellA) || isTextCell(cellB) ? ROW_TEXT_WEIGHT : 1;
      total += weight;
      if ((indexA.loose.get(keyA) ?? '') === (indexB.loose.get(keyB) ?? '')) same += weight;
    }
    return labelBoost(
      total === 0 ? 1 : same / total,
      indexA.rowLabels.get(i + 1),
      indexB.rowLabels.get(j + 1),
      indexA.loneTextInRow.get(i + 1),
      indexB.loneTextInRow.get(j + 1),
    );
  };
  return alignSequences(signaturesA, signaturesB, {
    similarity,
    threshold: ROW_THRESHOLD,
    equalGapThreshold: ROW_EQUAL_GAP_THRESHOLD,
  });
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
 * sheet still matches its counterpart.
 */
export function alignSheets(
  sheetA: SheetModel,
  sheetB: SheetModel,
  renames?: Map<string, string>,
): SheetAlignment {
  const alias: SheetAlias =
    renames && renames.size ? (name) => renames.get(name.toLowerCase()) ?? name : undefined;
  const indexA = indexSheet(sheetA, alias);
  const indexB = indexSheet(sheetB);
  let cols = alignColumns(indexA, indexB, null);
  let rows = alignRows(indexA, indexB, pairedPositions(cols));
  cols = alignColumns(indexA, indexB, pairedPositions(rows));
  rows = alignRows(indexA, indexB, pairedPositions(cols));
  return { rows, cols };
}

/** An AxisMap (old position -> new position) from an alignment. */
export function axisMapFrom(pairs: AlignPair[], oldLength: number, newLength: number): AxisMap {
  const map = Array.from({ length: oldLength + 1 }, () => 0);
  for (const pair of pairs) if (pair.a !== null && pair.b !== null) map[pair.a + 1] = pair.b + 1;
  return new AxisMap(map, newLength - oldLength);
}

/** How alike two sheets are, from 0 to 1: shared cells by formula shape or value. */
export function sheetSimilarity(sheetA: SheetModel, sheetB: SheetModel): number {
  return bagSimilarity(
    Object.values(sheetA.cells).map((cell) => looseSignature(cell)),
    Object.values(sheetB.cells).map((cell) => looseSignature(cell)),
  );
}

/** Match sheets old -> new: by exact name, then by content similarity (rename). */
export function matchSheets(a: WorkbookModel, b: WorkbookModel): WorkbookMatch {
  const pairs: SheetPair[] = [];
  const usedB = new Set<number>();
  const unmatchedA: number[] = [];
  a.sheets.forEach((sheet, i) => {
    const j = b.sheets.findIndex((other, k) => !usedB.has(k) && other.name === sheet.name);
    if (j >= 0) {
      pairs.push({ a: i, b: j });
      usedB.add(j);
    } else unmatchedA.push(i);
  });
  const unmatchedB = b.sheets.map((_, j) => j).filter((j) => !usedB.has(j));
  const candidates: Array<{ i: number; j: number; similarity: number }> = [];
  for (const i of unmatchedA) {
    for (const j of unmatchedB)
      candidates.push({ i, j, similarity: sheetSimilarity(a.sheets[i], b.sheets[j]) });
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
