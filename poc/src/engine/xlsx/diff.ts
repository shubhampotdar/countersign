/**
 * Two-way semantic diff of workbooks.
 *
 * - Sheets are matched by name, then by content similarity (renames).
 * - Rows and columns are aligned (see common/align.ts) so an inserted row does
 *   not make every cell below it look changed.
 * - Formulas are compared after rewriting the old formula for the structural
 *   change (exactly what Excel does when you insert a row), so references that
 *   merely shifted are not reported.
 * - Each changed cell is classified: input value, formula, recalculated value
 *   only (downstream effect), or formatting only.
 */
import { alignSequences, bagSimilarity, type AlignPair } from '../common/align';
import { toA1 } from './a1';
import {
  AxisMap, canonicalFormula, relativeSignature, shapeSignature, transformFormula, type SheetTransform,
} from './formula';
import { cellKey, type CellModel, type CellValue, type SheetModel, type WorkbookModel } from './types';
import { formatValue, valuesEqual, valueToString } from './values';

export type ChangeType = 'input' | 'formula' | 'recalc' | 'format';

export interface CellSnapshot {
  formula?: string;
  value: CellValue;
  text: string;
  numFmt?: string;
}

export interface CellChange {
  type: ChangeType;
  oldR: number; oldC: number; newR: number; newC: number;
  oldAddr: string; newAddr: string;
  before?: CellSnapshot;
  after?: CellSnapshot;
  /** A formula was replaced by a typed-in constant. */
  hardcoded?: boolean;
  /** The number format or style changed as well (the cell is classified by its content change). */
  formatToo?: boolean;
  /** Human label, e.g. "Interest rate" or "Interest rate · Year 3". */
  label?: string;
}

/**
 * Adjacent cells that changed the same way, shown as one entry: a growth
 * formula rewritten across 120 months is one run "B7:DQ7", not 120 lines.
 * Coordinates are in the new sheet.
 */
export interface ChangeRun {
  type: ChangeType;
  hardcoded?: boolean;
  r1: number; c1: number; r2: number; c2: number;
  range: string;
  count: number;
  label?: string;
  /** index of the run's first cell in SheetDiff.changes */
  first: number;
}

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
  input: number; formula: number; recalc: number; format: number;
  /** formulas replaced by typed numbers (a subset of `formula`) */
  hardcoded: number;
  rowsInserted: number; rowsDeleted: number; colsInserted: number; colsDeleted: number;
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
  counts: DiffCounts & { sheetsAdded: number; sheetsRemoved: number; sheetsRenamed: number; sheetsChanged: number };
  summary: string;
}

export interface SheetAlignment {
  rows: AlignPair[]; // 0-based indices -> row = idx + 1
  cols: AlignPair[];
}

export interface WorkbookMatch {
  /** old sheet index -> new sheet index (or null if removed) */
  pairs: Array<{ a: number | null; b: number | null }>;
}

const emptyCounts = (): DiffCounts => ({
  input: 0, formula: 0, recalc: 0, format: 0, hardcoded: 0, rowsInserted: 0, rowsDeleted: 0, colsInserted: 0, colsDeleted: 0,
});

// ---------------------------------------------------------------- signatures

type Alias = ((name: string) => string) | undefined;

function strongSig(cell: CellModel | undefined, alias?: Alias): string {
  if (!cell) return '';
  if (cell.formula) return 'F' + relativeSignature(cell.formula, cell.r, cell.c, alias);
  return 'V' + valueToString(cell.value);
}
function looseSig(cell: CellModel | undefined, alias?: Alias): string {
  if (!cell) return '';
  if (cell.formula) return 'F' + shapeSignature(cell.formula, alias);
  return 'V' + valueToString(cell.value);
}
const isText = (cell: CellModel | undefined) => !!cell && !cell.formula && typeof cell.value === 'string';

function at(s: SheetModel, r: number, c: number): CellModel | undefined {
  return s.cells[cellKey(r, c)];
}

// ---------------------------------------------------------------- alignment

/**
 * Per-sheet lookups computed once per comparison: signatures of every cell
 * (formula signatures are the expensive part), cells by row and column, and
 * the label of each row and column.
 */
interface SheetIndex {
  s: SheetModel;
  strong: Map<string, string>;
  loose: Map<string, string>;
  byRow: Map<number, CellModel[]>;
  byCol: Map<number, CellModel[]>;
  /** first text constant in each row / column (its label) */
  rowLab: Map<number, string>;
  colLab: Map<number, string>;
  /** rows / columns holding exactly one cell, a text constant (titles, notes): its position on the other axis */
  rowSingle: Map<number, number>;
  colSingle: Map<number, number>;
}

function indexSheet(s: SheetModel, alias?: Alias): SheetIndex {
  const ix: SheetIndex = { s, strong: new Map(), loose: new Map(), byRow: new Map(), byCol: new Map(), rowLab: new Map(), colLab: new Map(), rowSingle: new Map(), colSingle: new Map() };
  const cells = Object.values(s.cells).sort((a, b) => a.r - b.r || a.c - b.c);
  for (const cell of cells) {
    const k = cellKey(cell.r, cell.c);
    ix.strong.set(k, strongSig(cell, alias));
    ix.loose.set(k, looseSig(cell, alias));
    if (!ix.byRow.has(cell.r)) ix.byRow.set(cell.r, []);
    if (!ix.byCol.has(cell.c)) ix.byCol.set(cell.c, []);
    ix.byRow.get(cell.r)!.push(cell);
    ix.byCol.get(cell.c)!.push(cell);
    if (isText(cell) && String(cell.value).trim()) {
      const t = String(cell.value).trim();
      if (!ix.rowLab.has(cell.r)) ix.rowLab.set(cell.r, t);
      if (!ix.colLab.has(cell.c)) ix.colLab.set(cell.c, t);
    }
  }
  for (const [r, list] of ix.byRow) if (list.length === 1 && isText(list[0])) ix.rowSingle.set(r, list[0].c);
  for (const [c, list] of ix.byCol) if (list.length === 1 && isText(list[0])) ix.colSingle.set(c, list[0].r);
  return ix;
}

/**
 * Inside a gap between exact matches, two rows (or columns) with the same
 * label are the same row even if every formula in it changed (a growth
 * formula rewritten across 120 months is a formula change, not a deleted and
 * an inserted row). A title or note that is the only cell of its row pairs
 * with one in the same place.
 */
function labelBoost(sim: number, labA: string | undefined, labB: string | undefined, singleA: number | undefined, singleB: number | undefined): number {
  if (labA && labA === labB) return Math.max(sim, 0.65);
  if (singleA !== undefined && singleA === singleB) return Math.max(sim, 0.5);
  return sim;
}

function alignColumns(A: SheetIndex, B: SheetIndex, rowPairs: Array<[number, number]> | null): AlignPair[] {
  const rowsA = rowPairs ? rowPairs.map((p) => p[0]) : range(1, A.s.rowCount);
  const rowsB = rowPairs ? rowPairs.map((p) => p[1]) : range(1, B.s.rowCount);
  const sigA: string[] = [], sigB: string[] = [];
  const bagA: string[][] = [], bagB: string[][] = [];
  const valA: string[][] = [], valB: string[][] = [];
  const build = (X: SheetIndex, rows: number[], sig: string[], bag: string[][], val: string[][]) => {
    for (let c = 1; c <= X.s.colCount; c++) {
      sig.push(rows.map((r) => X.strong.get(cellKey(r, c)) ?? '').join('\u0001'));
      const cells = X.byCol.get(c) ?? [];
      bag.push(cells.map((x) => X.loose.get(cellKey(x.r, x.c))!));
      val.push(cells.map((x) => valueToString(x.value)));
    }
  };
  build(A, rowsA, sigA, bagA, valA);
  build(B, rowsB, sigB, bagB, valB);
  return alignSequences(sigA, sigB, {
    // time-series columns often share formula shapes; cached values break the tie
    similarity: (i, j) => labelBoost(
      0.8 * bagSimilarity(bagA[i], bagB[j]) + 0.2 * bagSimilarity(valA[i], valB[j]),
      A.colLab.get(i + 1), B.colLab.get(j + 1), A.colSingle.get(i + 1), B.colSingle.get(j + 1)),
    threshold: 0.4,
    equalGapThreshold: 0.1,
  });
}

function alignRows(A: SheetIndex, B: SheetIndex, colPairs: Array<[number, number]>): AlignPair[] {
  const sigA: string[] = [], sigB: string[] = [];
  for (let r = 1; r <= A.s.rowCount; r++) sigA.push(colPairs.map(([ca]) => A.strong.get(cellKey(r, ca)) ?? '').join('\u0001'));
  for (let r = 1; r <= B.s.rowCount; r++) sigB.push(colPairs.map(([, cb]) => B.strong.get(cellKey(r, cb)) ?? '').join('\u0001'));
  const similarity = (i: number, j: number) => {
    let total = 0, same = 0;
    for (const [ca, cb] of colPairs) {
      const ka = cellKey(i + 1, ca), kb = cellKey(j + 1, cb);
      const x = A.s.cells[ka], y = B.s.cells[kb];
      if (!x && !y) continue;
      const w = isText(x) || isText(y) ? 3 : 1;
      total += w;
      if ((A.loose.get(ka) ?? '') === (B.loose.get(kb) ?? '')) same += w;
    }
    return labelBoost(total === 0 ? 1 : same / total, A.rowLab.get(i + 1), B.rowLab.get(j + 1), A.rowSingle.get(i + 1), B.rowSingle.get(j + 1));
  };
  return alignSequences(sigA, sigB, { similarity, threshold: 0.3, equalGapThreshold: 0.15 });
}

function range(a: number, b: number): number[] {
  const out: number[] = [];
  for (let i = a; i <= b; i++) out.push(i);
  return out;
}

const pairsOf = (p: AlignPair[]) =>
  p.filter((x) => x.a !== null && x.b !== null).map((x) => [x.a! + 1, x.b! + 1] as [number, number]);

/**
 * Align the rows and columns of an old and a new sheet. `renames` maps
 * lower-cased old sheet names to new names, so a formula pointing at a renamed
 * sheet still matches its counterpart.
 */
export function alignSheets(A: SheetModel, B: SheetModel, renames?: Map<string, string>): SheetAlignment {
  const alias: Alias = renames && renames.size ? (n) => renames.get(n.toLowerCase()) ?? n : undefined;
  const ia = indexSheet(A, alias), ib = indexSheet(B);
  let cols = alignColumns(ia, ib, null);
  let rows = alignRows(ia, ib, pairsOf(cols));
  cols = alignColumns(ia, ib, pairsOf(rows));
  rows = alignRows(ia, ib, pairsOf(cols));
  return { rows, cols };
}

export function axisMapFrom(pairs: AlignPair[], oldLen: number, newLen: number): AxisMap {
  const map = new Array<number>(oldLen + 1).fill(0);
  for (const p of pairs) if (p.a !== null && p.b !== null) map[p.a + 1] = p.b + 1;
  return new AxisMap(map, newLen - oldLen);
}

export function sheetSimilarity(A: SheetModel, B: SheetModel): number {
  return bagSimilarity(Object.values(A.cells).map((x) => looseSig(x)), Object.values(B.cells).map((x) => looseSig(x)));
}

/** Match sheets old -> new: by exact name, then by content similarity (rename). */
export function matchSheets(a: WorkbookModel, b: WorkbookModel): WorkbookMatch {
  const pairs: Array<{ a: number | null; b: number | null }> = [];
  const usedB = new Set<number>();
  const unmatchedA: number[] = [];
  a.sheets.forEach((s, i) => {
    const j = b.sheets.findIndex((t, k) => !usedB.has(k) && t.name === s.name);
    if (j >= 0) { pairs.push({ a: i, b: j }); usedB.add(j); } else unmatchedA.push(i);
  });
  const unmatchedB = b.sheets.map((_, j) => j).filter((j) => !usedB.has(j));
  const cand: Array<[number, number, number]> = [];
  for (const i of unmatchedA) for (const j of unmatchedB) cand.push([i, j, sheetSimilarity(a.sheets[i], b.sheets[j])]);
  cand.sort((x, y) => y[2] - x[2]);
  const doneA = new Set<number>();
  for (const [i, j, s] of cand) {
    if (s < 0.5 || doneA.has(i) || usedB.has(j)) continue;
    pairs.push({ a: i, b: j }); doneA.add(i); usedB.add(j);
  }
  for (const i of unmatchedA) if (!doneA.has(i)) pairs.push({ a: i, b: null });
  for (const j of unmatchedB) if (!usedB.has(j)) pairs.push({ a: null, b: j });
  return { pairs };
}

// ---------------------------------------------------------------- labels

export function rowLabel(s: SheetModel, r: number, beforeCol?: number): string | undefined {
  const maxC = beforeCol ? beforeCol - 1 : s.colCount;
  for (let c = 1; c <= Math.max(maxC, 1); c++) {
    const cell = at(s, r, c);
    if (cell && !cell.formula && typeof cell.value === 'string' && cell.value.trim()) return cell.value.trim();
  }
  return undefined;
}
export function colLabel(s: SheetModel, c: number, beforeRow: number): string | undefined {
  // nearest column header above the cell: a bold constant (header rows), shown as displayed ("Year 3")
  for (let r = beforeRow - 1; r >= 1; r--) {
    const cell = at(s, r, c);
    if (!cell || cell.formula || cell.value === null || cell.value === '') continue;
    if (!(cell.styleKey ?? '').split('|').includes('b')) continue;
    if (typeof cell.value === 'string') return cell.value.trim();
    if (typeof cell.value === 'number') return (cell.text ?? String(cell.value)).trim();
  }
  return undefined;
}
function cellLabel(s: SheetModel, r: number, c: number): string | undefined {
  const rl = rowLabel(s, r, c);
  const own = at(s, r, c);
  // the cell is the row's label itself (a tenant name, a line item): no column header needed
  if (rl && isText(own) && String(own!.value).trim() === rl) return rl;
  const cl = colLabel(s, c, r);
  if (rl && cl && rl !== cl) return `${rl} · ${cl}`;
  return rl ?? cl;
}

export function snapshot(cell: CellModel | undefined): CellSnapshot | undefined {
  if (!cell) return undefined;
  return {
    formula: cell.formula,
    value: cell.value,
    text: cell.text ?? formatValue(cell.value, cell.numFmt),
    numFmt: cell.numFmt,
  };
}

// ---------------------------------------------------------------- diff

export interface DiffContext {
  match: WorkbookMatch;
  alignments: Map<number, SheetAlignment>; // keyed by old sheet index
  /** lower-cased old sheet name -> transform to new layout */
  transforms: Map<string, SheetTransform>;
}

export function buildDiffContext(a: WorkbookModel, b: WorkbookModel): DiffContext {
  const match = matchSheets(a, b);
  const alignments = new Map<number, SheetAlignment>();
  const transforms = new Map<string, SheetTransform>();
  const renames = new Map<string, string>();
  for (const p of match.pairs) {
    if (p.a !== null && p.b !== null && a.sheets[p.a].name !== b.sheets[p.b].name) renames.set(a.sheets[p.a].name.toLowerCase(), b.sheets[p.b].name);
  }
  for (const p of match.pairs) {
    if (p.a === null) continue;
    const A = a.sheets[p.a];
    if (p.b === null) {
      transforms.set(A.name.toLowerCase(), { newName: null, rows: AxisMap.identity(), cols: AxisMap.identity() });
      continue;
    }
    const B = b.sheets[p.b];
    const al = alignSheets(A, B, renames);
    alignments.set(p.a, al);
    transforms.set(A.name.toLowerCase(), {
      newName: B.name,
      rows: axisMapFrom(al.rows, A.rowCount, B.rowCount),
      cols: axisMapFrom(al.cols, A.colCount, B.colCount),
    });
  }
  return { match, alignments, transforms };
}

export function diffWorkbooks(a: WorkbookModel, b: WorkbookModel, ctx = buildDiffContext(a, b)): WorkbookDiff {
  const lookup = (name: string) => ctx.transforms.get(name.toLowerCase());
  const sheets: SheetDiff[] = [];
  for (const p of ctx.match.pairs) {
    if (p.a === null) {
      const B = b.sheets[p.b!];
      sheets.push({
        status: 'added', newName: B.name, newIndex: p.b!,
        rows: range(1, B.rowCount).map((r) => ({ old: null, new: r, status: 'inserted' })),
        cols: range(1, B.colCount).map((c) => ({ old: null, new: c, status: 'inserted' })),
        changes: [], runs: [], structural: [], counts: emptyCounts(),
      });
      continue;
    }
    const A = a.sheets[p.a];
    if (p.b === null) {
      sheets.push({
        status: 'removed', oldName: A.name, oldIndex: p.a,
        rows: range(1, A.rowCount).map((r) => ({ old: r, new: null, status: 'deleted' })),
        cols: range(1, A.colCount).map((c) => ({ old: c, new: null, status: 'deleted' })),
        changes: [], runs: [], structural: [], counts: emptyCounts(),
      });
      continue;
    }
    const B = b.sheets[p.b];
    const al = ctx.alignments.get(p.a)!;
    sheets.push(diffSheet(A, B, al, lookup, p.a, p.b));
  }
  // order: by new index, removed sheets after their old neighbours
  sheets.sort((x, y) => (x.newIndex ?? (x.oldIndex! + 0.5)) - (y.newIndex ?? (y.oldIndex! + 0.5)));

  const counts = { ...emptyCounts(), sheetsAdded: 0, sheetsRemoved: 0, sheetsRenamed: 0, sheetsChanged: 0 };
  for (const s of sheets) {
    if (s.status === 'added') counts.sheetsAdded++;
    if (s.status === 'removed') counts.sheetsRemoved++;
    if (s.status === 'renamed') counts.sheetsRenamed++;
    const c = s.counts;
    if (c.input + c.formula + c.recalc + c.format + c.rowsInserted + c.rowsDeleted + c.colsInserted + c.colsDeleted > 0) counts.sheetsChanged++;
    for (const k of Object.keys(c) as (keyof DiffCounts)[]) counts[k] += c[k];
  }
  return { sheets, counts, summary: summarize(counts) };
}

function diffSheet(
  A: SheetModel, B: SheetModel, al: SheetAlignment,
  lookup: (n: string) => SheetTransform | undefined, ia: number, ib: number,
): SheetDiff {
  const toEntry = (p: AlignPair): AxisEntry => ({
    old: p.a === null ? null : p.a + 1,
    new: p.b === null ? null : p.b + 1,
    status: p.a === null ? 'inserted' : p.b === null ? 'deleted' : 'same',
  });
  const rows = al.rows.map(toEntry);
  const cols = al.cols.map(toEntry);
  const counts = emptyCounts();
  const structural: StructuralChange[] = [];
  for (const e of rows) {
    if (e.status === 'inserted' && rowHasContent(B, e.new!)) {
      counts.rowsInserted++;
      structural.push({ kind: 'row-inserted', index: e.new!, label: rowLabel(B, e.new!) });
    } else if (e.status === 'deleted' && rowHasContent(A, e.old!)) {
      counts.rowsDeleted++;
      structural.push({ kind: 'row-deleted', index: e.old!, label: rowLabel(A, e.old!) });
    }
  }
  for (const e of cols) {
    if (e.status === 'inserted' && colHasContent(B, e.new!)) {
      counts.colsInserted++;
      structural.push({ kind: 'col-inserted', index: e.new!, label: colLabel(B, e.new!, B.rowCount + 1) });
    } else if (e.status === 'deleted' && colHasContent(A, e.old!)) {
      counts.colsDeleted++;
      structural.push({ kind: 'col-deleted', index: e.old!, label: colLabel(A, e.old!, A.rowCount + 1) });
    }
  }

  const changes: CellChange[] = [];
  const rowPairs = rows.filter((e) => e.status === 'same');
  const colPairs = cols.filter((e) => e.status === 'same');
  for (const re of rowPairs) {
    for (const ce of colPairs) {
      const x = at(A, re.old!, ce.old!);
      const y = at(B, re.new!, ce.new!);
      if (!x && !y) continue;
      const ch = classify(x, y, A.name, lookup);
      if (!ch) continue;
      counts[ch.type]++;
      if (ch.hardcoded) counts.hardcoded++;
      const formatToo = ch.type !== 'format' && !!x && !!y && ((x.numFmt ?? '') !== (y.numFmt ?? '') || (x.styleKey ?? '') !== (y.styleKey ?? ''));
      changes.push({
        type: ch.type,
        hardcoded: ch.hardcoded || undefined,
        formatToo: formatToo || undefined,
        oldR: re.old!, oldC: ce.old!, newR: re.new!, newC: ce.new!,
        oldAddr: toA1(re.old!, ce.old!), newAddr: toA1(re.new!, ce.new!),
        before: snapshot(x), after: snapshot(y),
        label: cellLabel(B, re.new!, ce.new!) ?? cellLabel(A, re.old!, ce.old!),
      });
    }
  }
  const order: Record<ChangeType, number> = { input: 0, formula: 1, format: 2, recalc: 3 };
  changes.sort((p, q) => p.newR - q.newR || p.newC - q.newC || order[p.type] - order[q.type]);
  const renamed = A.name !== B.name;
  const any = changes.length + structural.length > 0;
  return {
    status: renamed ? 'renamed' : any ? 'modified' : 'unchanged',
    oldName: A.name, newName: B.name, oldIndex: ia, newIndex: ib,
    rows, cols, changes, runs: groupRuns(changes, B), structural, counts,
  };
}

const TYPE_ORDER: Record<ChangeType, number> = { input: 0, formula: 1, format: 2, recalc: 3 };

/** What makes two adjacent changes "the same change" for grouping. */
function runKey(ch: CellChange): string {
  const rel = (s: CellSnapshot | undefined, r: number, c: number) => (s?.formula ? relativeSignature(s.formula, r, c) : '∅');
  switch (ch.type) {
    case 'formula':
      return ch.hardcoded ? `H|${rel(ch.before, ch.oldR, ch.oldC)}` : `F|${rel(ch.before, ch.oldR, ch.oldC)}→${rel(ch.after, ch.newR, ch.newC)}`;
    case 'input': return `I|${ch.before?.text ?? ''}→${ch.after?.text ?? ''}`;
    case 'format': return `S|${ch.before?.numFmt ?? ''}→${ch.after?.numFmt ?? ''}`;
    default: return 'R';
  }
}

/**
 * Group changes into runs: connected blocks of adjacent cells with the same
 * run key. A block that fills its bounding rectangle is one run; any other
 * shape is split into row or column segments, whichever gives fewer runs.
 */
export function groupRuns(changes: CellChange[], B: SheetModel): ChangeRun[] {
  const keys = changes.map(runKey);
  const at = new Map<string, number>();
  changes.forEach((ch, i) => at.set(cellKey(ch.newR, ch.newC), i));
  const seen = new Uint8Array(changes.length);
  const runs: ChangeRun[] = [];
  const make = (idx: number[]): ChangeRun => {
    idx.sort((a, b) => changes[a].newR - changes[b].newR || changes[a].newC - changes[b].newC);
    const f = changes[idx[0]], l = changes[idx[idx.length - 1]];
    const r1 = f.newR, c1 = f.newC, r2 = l.newR, c2 = l.newC;
    let label = f.label;
    if (idx.length > 1 && r1 === r2) label = rowLabel(B, r1, c1) ?? f.label;
    else if (idx.length > 1 && c1 === c2) label = colLabel(B, c1, r1) ?? rowLabel(B, r1, c1) ?? f.label;
    return {
      type: f.type, hardcoded: f.hardcoded, r1, c1, r2, c2,
      range: idx.length === 1 ? f.newAddr : `${toA1(r1, c1)}:${toA1(r2, c2)}`,
      count: idx.length, label, first: idx[0],
    };
  };
  const segments = (idx: number[], byRow: boolean): number[][] => {
    const lines = new Map<number, number[]>();
    for (const i of idx) {
      const k = byRow ? changes[i].newR : changes[i].newC;
      if (!lines.has(k)) lines.set(k, []);
      lines.get(k)!.push(i);
    }
    const out: number[][] = [];
    for (const list of lines.values()) {
      list.sort((a, b) => byRow ? changes[a].newC - changes[b].newC : changes[a].newR - changes[b].newR);
      let cur: number[] = [];
      for (const i of list) {
        const prev = cur[cur.length - 1];
        const adjacent = prev !== undefined && (byRow ? changes[i].newC === changes[prev].newC + 1 : changes[i].newR === changes[prev].newR + 1);
        if (prev !== undefined && !adjacent) { out.push(cur); cur = []; }
        cur.push(i);
      }
      if (cur.length) out.push(cur);
    }
    return out;
  };
  for (let i = 0; i < changes.length; i++) {
    if (seen[i]) continue;
    const comp: number[] = [];
    const stack = [i];
    seen[i] = 1;
    while (stack.length) {
      const j = stack.pop()!;
      comp.push(j);
      const { newR: r, newC: c } = changes[j];
      for (const [dr, dc] of [[0, 1], [0, -1], [1, 0], [-1, 0]]) {
        const k = at.get(cellKey(r + dr, c + dc));
        if (k !== undefined && !seen[k] && keys[k] === keys[j]) { seen[k] = 1; stack.push(k); }
      }
    }
    let minR = Infinity, maxR = 0, minC = Infinity, maxC = 0;
    for (const j of comp) {
      minR = Math.min(minR, changes[j].newR); maxR = Math.max(maxR, changes[j].newR);
      minC = Math.min(minC, changes[j].newC); maxC = Math.max(maxC, changes[j].newC);
    }
    if (comp.length === (maxR - minR + 1) * (maxC - minC + 1)) { runs.push(make(comp)); continue; }
    const rowsSplit = segments(comp, true), colsSplit = segments(comp, false);
    for (const seg of rowsSplit.length <= colsSplit.length ? rowsSplit : colsSplit) runs.push(make(seg));
  }
  runs.sort((p, q) => p.r1 - q.r1 || p.c1 - q.c1 || TYPE_ORDER[p.type] - TYPE_ORDER[q.type]);
  return runs;
}

export function rowHasContent(s: SheetModel, r: number): boolean {
  for (let c = 1; c <= s.colCount; c++) if (at(s, r, c)) return true;
  return false;
}
export function colHasContent(s: SheetModel, c: number): boolean {
  for (let r = 1; r <= s.rowCount; r++) if (at(s, r, c)) return true;
  return false;
}

/** Functions whose value changes on every recalculation: value drift is not a change. */
const VOLATILE = /\b(NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY|OFFSET|INDIRECT|CELL|INFO)\s*\(/i;

/** Classify the difference between an old and new cell at aligned positions. */
export function classify(
  x: CellModel | undefined, y: CellModel | undefined, oldSheet: string,
  lookup: (n: string) => SheetTransform | undefined,
): { type: ChangeType; hardcoded?: boolean } | null {
  const xEmpty = !x || (!x.formula && (x.value === null || x.value === ''));
  const yEmpty = !y || (!y.formula && (y.value === null || y.value === ''));
  if (xEmpty && yEmpty) return null;
  const xf = x?.formula, yf = y?.formula;
  if (xf && yf) {
    const expected = canonicalFormula(transformFormula(xf, oldSheet, lookup));
    if (expected !== canonicalFormula(yf)) return { type: 'formula' };
    if (!valuesEqual(x!.value, y!.value) && !VOLATILE.test(yf)) return { type: 'recalc' };
    if ((x!.numFmt ?? '') !== (y!.numFmt ?? '') || (x!.styleKey ?? '') !== (y!.styleKey ?? '')) return { type: 'format' };
    return null;
  }
  if (xf && !yf) return { type: 'formula', hardcoded: !yEmpty };
  if (!xf && yf) return { type: 'formula' };
  if (xEmpty !== yEmpty || !valuesEqual(x!.value, y!.value)) return { type: 'input' };
  if ((x!.numFmt ?? '') !== (y!.numFmt ?? '') || (x!.styleKey ?? '') !== (y!.styleKey ?? '')) return { type: 'format' };
  return null;
}

const plural = (n: number, one: string, many = one + 's') => `${n} ${n === 1 ? one : many}`;

export function summarize(c: WorkbookDiff['counts']): string {
  const cells = c.input + c.formula + c.recalc + c.format;
  const parts: string[] = [];
  const kinds: string[] = [];
  if (c.input) kinds.push(plural(c.input, 'input'));
  if (c.formula) kinds.push(plural(c.formula, 'formula', 'formulas') + (c.hardcoded ? ` (${c.hardcoded === c.formula ? (c.hardcoded === 1 ? 'replaced' : 'all replaced') : `${c.hardcoded} replaced`} by typed numbers)` : ''));
  if (c.recalc) kinds.push(`${c.recalc} recalculated`);
  if (c.format) kinds.push(`${c.format} formatting`);
  if (cells) {
    parts.push(`${plural(cells, 'cell')} changed on ${plural(c.sheetsChanged, 'sheet')}: ${kinds.join(', ')}`);
  }
  const struct: string[] = [];
  if (c.rowsInserted) struct.push(`${plural(c.rowsInserted, 'row')} inserted`);
  if (c.rowsDeleted) struct.push(`${plural(c.rowsDeleted, 'row')} deleted`);
  if (c.colsInserted) struct.push(`${plural(c.colsInserted, 'column')} inserted`);
  if (c.colsDeleted) struct.push(`${plural(c.colsDeleted, 'column')} deleted`);
  if (c.sheetsAdded) struct.push(`${plural(c.sheetsAdded, 'sheet')} added`);
  if (c.sheetsRemoved) struct.push(`${plural(c.sheetsRemoved, 'sheet')} removed`);
  if (c.sheetsRenamed) struct.push(`${plural(c.sheetsRenamed, 'sheet')} renamed`);
  if (struct.length) parts.push(struct.join(', '));
  return parts.length ? parts.join('; ') : 'No changes';
}
