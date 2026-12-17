/**
 * Generic sequence alignment used for spreadsheet rows/columns and document paragraphs.
 *
 * Two passes:
 *  1. exact anchors: longest common subsequence over strong signatures (hashes);
 *  2. inside each gap between anchors, pair up elements by similarity
 *     (Needleman–Wunsch style DP that maximises total similarity, gaps free).
 * Unpaired old elements are deletions, unpaired new elements are insertions.
 *
 * Both passes can cost the product of the two lengths, so they draw on a work
 * budget shared by every alignment of one comparison (`AlignBudget`). Past it,
 * anchors come from signatures that occur once on each side, and a gap is
 * paired by position; the budget records each gap paired that way, so the
 * caller can say its result is coarser.
 */

/**
 * One step of an alignment. `a` is the index in the old sequence and `b` in
 * the new one (both 0-based); exact = identical signature, similar = paired by
 * similarity inside a gap.
 */
export type AlignPair =
  | { a: number; b: number; kind: 'exact' | 'similar' }
  | { a: number; b: null; kind: 'deleted' }
  | { a: null; b: number; kind: 'inserted' };

export interface AlignOptions {
  /** Similarity in [0,1] between old[i] and new[j] (only called inside gaps). */
  similarity: (i: number, j: number) => number;
  /** Minimum similarity to pair two elements in an unequal-size gap. */
  threshold?: number;
  /** Minimum similarity to pair elements when a gap has equal sizes on both sides. */
  equalGapThreshold?: number;
  /**
   * What comparing old[i] costs, in the parts the similarity function visits
   * (a row's cells, a paragraph's words); 1 when not given. A gap is paired by
   * similarity only while the budget covers these costs.
   */
  weightA?: (i: number) => number;
  /** The same for new[j]. */
  weightB?: (j: number) => number;
  /** The comparison's budget, shared by its alignments; a fresh one when not given. */
  budget?: AlignBudget;
  /**
   * The signature of an empty element (an empty row), when there is one. Empty
   * elements are never anchors: one is like any other, so anchoring on one
   * pairs whichever comes first, and a block whose every signature changed
   * (its formulas all reach past a row put in above them) then reads as
   * deleted and put back across the empty row (the real-file run, Enron
   * test_model_from_Erin). They still pair, as they are, at the ends of the
   * gaps between anchors, and by similarity inside them.
   */
  blank?: string;
  /**
   * Drop a crossing: a run of anchors with only deletions on one side of it
   * and only insertions on the other, each longer than the run. The run is a
   * coincidence (=A111 in one version reads, relative to its row, as =A95 in
   * the other) and the lines around it are the same lines shifted; their gap
   * is then paired by similarity, which pairs the run again where it is
   * truly the best pairing (the real-file run, Enron test_model_from_Erin).
   */
  uncross?: boolean;
  /**
   * Whether old[i] and new[j], equal by signature, are also alike past it.
   * A block deleted (or inserted) among lines equal to it can sit at any of
   * several places with as many lines paired; it is put where the most
   * paired lines are alike this way. A sheet's rows of one formula filled
   * down are all equal, and a row deleted from them read as the last row
   * deleted; what each row reads on another sheet places it (the real-file
   * run, an inventory workbook asked 8,254 conflicts).
   */
  alike?: (i: number, j: number) => boolean;
}

/** Most lines a block is slid over, each way, when placing it (AlignOptions.alike). */
const MAX_SLIDE = 100_000;

/** Pairing threshold when the caller sets none: more alike than not. */
const DEFAULT_THRESHOLD = 0.5;

/**
 * Largest LCS table (old length x new length) built exactly. The table is a
 * Uint32Array, so this caps it at 24 MB; larger inputs are searched for the
 * shortest edit script, or anchored on signatures that occur once on each side.
 */
const MAX_LCS_TABLE = 6_000_000;

/**
 * Largest edit distance the shortest-edit-script search follows. Its trace
 * holds (distance + 1)² numbers, 16 MB at this distance.
 */
const MAX_EDIT_DISTANCE = 2_000;

/**
 * Steps of the shortest-edit-script search allowed per line searched even
 * when the comparison's LCS budget is spent: enough for two versions a
 * handful of lines apart, and linear in the lines, so a workbook of many
 * sheets that each differ in a line or two is still aligned exactly.
 */
const EDIT_SCRIPT_FLOOR = 16;

/**
 * Largest gap (old length x new length) paired through the similarity table.
 * Each entry costs one call to the caller's similarity function, which for
 * rows compares every aligned column, so bigger gaps are paired by position.
 */
const MAX_GAP_TABLE = 250_000;

/**
 * LCS work one comparison may spend: table cells, and steps of the
 * shortest-edit-script search. About 0.5 s on an Apple M3 Pro; see
 * `benchmarks/engine/cases/diffs.ts` (diffWorkbooks-tall-sheets).
 */
export const LCS_BUDGET = 300_000_000;

/**
 * Similarity work one comparison may spend pairing gaps: one unit per part
 * compared (a cell, a word), plus `CALL_COST` per pair. About half a
 * second on an Apple M3 Pro, measured on rows of a sheet: 1.2 ns a unit for
 * 30,000 rows of ten cells, one changed in each, with a row unchanged every
 * 500; 1.6 ns for 662,000 rows of one cell, as in
 * `benchmarks/engine/cases/diffs.ts` (diffWorkbooks-repeated-rows). Each
 * gap paired by similarity takes a table of 8 bytes a pair, let go once the
 * gap is paired.
 */
export const SIMILARITY_BUDGET = 400_000_000;

/**
 * What one pair in a similarity table costs besides the parts compared: the
 * call and the table's own work, about 40 ns (measured with rows of one cell).
 */
const CALL_COST = 25;

/** Tolerance when retracing the similarity table, which holds floating-point sums. */
const EPSILON = 1e-12;

/**
 * Work left for the alignments of one comparison (a diff of two workbooks,
 * two documents). Beyond it each alignment falls back to linear passes.
 */
export class AlignBudget {
  /** Gaps paired by position because pairing them by similarity cost more than was left. */
  coarseGaps = 0;

  constructor(
    /** LCS work left. */
    public lcs: number = LCS_BUDGET,
    /** Similarity work left. */
    public similarity: number = SIMILARITY_BUDGET,
  ) {}

  /** Take `units` of LCS work if that many are left. */
  takeLcs(units: number): boolean {
    if (units > this.lcs) return false;
    this.lcs -= units;
    return true;
  }

  /** Take `units` of similarity work if that many are left. */
  takeSimilarity(units: number): boolean {
    if (units > this.similarity) return false;
    this.similarity -= units;
    return true;
  }
}

/** Pairs of indices whose elements are identical, in increasing order on both sides. */
type IndexPair = [number, number];

/** Each signature as a number, equal numbers for equal signatures, so comparing two costs nothing. */
function intern(
  sigA: string[],
  sigB: string[],
): { a: Int32Array; b: Int32Array; distinct: number; ids: Map<string, number> } {
  const ids = new Map<string, number>();
  const idsOf = (sigs: string[]): Int32Array => {
    const out = new Int32Array(sigs.length);
    for (let i = 0; i < sigs.length; i++) {
      let id = ids.get(sigs[i]);
      if (id === undefined) {
        id = ids.size;
        ids.set(sigs[i], id);
      }
      out[i] = id;
    }
    return out;
  };
  const a = idsOf(sigA);
  const b = idsOf(sigB);
  return { a, b, distinct: ids.size, ids };
}

/** `sigs` with every `blank` read as `instead`, an id the other side never holds. */
function apart(sigs: Int32Array, blank: number, instead: number): Int32Array {
  if (!sigs.includes(blank)) return sigs;
  const out = sigs.slice();
  for (let i = 0; i < out.length; i++) if (out[i] === blank) out[i] = instead;
  return out;
}

/**
 * LCS of two signature arrays; returns index pairs, flat (old, new, old, new...)
 * as a sheet can have a million. Trims common prefix/suffix first.
 */
function lcsPairs(a: Int32Array, b: Int32Array, distinct: number, budget: AlignBudget): number[] {
  let start = 0;
  while (start < a.length && start < b.length && a[start] === b[start]) start++;
  let endA = a.length - 1;
  let endB = b.length - 1;
  while (endA >= start && endB >= start && a[endA] === b[endB]) {
    endA--;
    endB--;
  }
  const pairs: number[] = [];
  for (let i = 0; i < start; i++) pairs.push(i, i);
  const middleA = endA - start + 1;
  const middleB = endB - start + 1;
  if (middleA > 0 && middleB > 0) {
    const cells = middleA * middleB;
    const middle =
      (cells <= MAX_LCS_TABLE && budget.takeLcs(cells)
        ? exactLcs(a, b, start, endA, endB)
        : editScriptLcs(a, b, start, endA, endB, budget)) ??
      uniqueAnchors(a, b, distinct, start, endA, endB);
    for (const [i, j] of middle) pairs.push(i, j);
  }
  const suffixShift = endB - endA;
  for (let i = endA + 1; i < a.length; i++) pairs.push(i, i + suffixShift);
  return pairs;
}

/** The longest common subsequence of a[start..endA] and b[start..endB], from the full table. */
function exactLcs(
  a: Int32Array,
  b: Int32Array,
  start: number,
  endA: number,
  endB: number,
): IndexPair[] {
  const n = endA - start + 1;
  const m = endB - start + 1;
  const width = m + 1;
  const table = new Uint32Array((n + 1) * width);
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      table[i * width + j] =
        a[start + i] === b[start + j]
          ? table[(i + 1) * width + j + 1] + 1
          : Math.max(table[(i + 1) * width + j], table[i * width + j + 1]);
    }
  }
  const pairs: IndexPair[] = [];
  let i = 0;
  let j = 0;
  while (i < n && j < m) {
    if (a[start + i] === b[start + j]) {
      pairs.push([start + i, start + j]);
      i++;
      j++;
    } else if (table[(i + 1) * width + j] >= table[i * width + j + 1]) i++;
    else j++;
  }
  return pairs;
}

/**
 * A longest common subsequence of a[start..endA] and b[start..endB] by
 * Myers' shortest-edit-script search, which costs the lengths times the
 * number of lines that differ: cheap for two versions that are mostly the
 * same, however long. Null when the search would pass MAX_EDIT_DISTANCE or
 * spend more than the budget's LCS work, or EDIT_SCRIPT_FLOOR steps a line
 * when that is more (what it spent is taken from the budget either way).
 */
function editScriptLcs(
  a: Int32Array,
  b: Int32Array,
  start: number,
  endA: number,
  endB: number,
  budget: AlignBudget,
): IndexPair[] | null {
  const n = endA - start + 1;
  const m = endB - start + 1;
  const limit = Math.min(n + m, MAX_EDIT_DISTANCE);
  const offset = limit + 1;
  // the furthest x reached on each diagonal k = x - y (at k + offset), -1 where no path stays in bounds
  const furthest = new Int32Array(2 * limit + 3).fill(-1);
  // the furthest points after each distance d, diagonals -d..d
  const trace: Int32Array[] = [];
  const allowed = Math.max(budget.lcs, EDIT_SCRIPT_FLOOR * (n + m));
  let work = 0;
  const spend = (): void => {
    budget.lcs -= Math.min(work, budget.lcs);
  };
  for (let d = 0; d <= limit; d++) {
    for (let k = -d; k <= d; k += 2) {
      const step = d === 0 ? DOWN : stepFrom(furthest, offset, k, d, n, m);
      work++;
      if (step === NOWHERE) {
        furthest[offset + k] = -1;
        continue;
      }
      let x = d === 0 ? 0 : stepX(furthest, offset, k, step);
      let y = x - k;
      while (x < n && y < m && a[start + x] === b[start + y]) {
        x++;
        y++;
        work++;
      }
      furthest[offset + k] = x;
      if (x === n && y === m) {
        spend();
        return retrace(trace, start, n, m);
      }
    }
    trace.push(furthest.slice(offset - d, offset + d + 1));
    if (work > allowed) break;
  }
  spend();
  return null;
}

/** How a path reaches diagonal k at distance d: down from k + 1 (an insertion), across from k - 1 (a deletion). */
const DOWN = 1;
const ACROSS = 2;
const NOWHERE = 0;

/**
 * How a path on diagonal k starts at distance d, from the furthest points at
 * distance d - 1 (`points[base + k]`): one line down from diagonal k + 1 or
 * one across from k - 1, whichever reaches further without leaving the n x m
 * graph (down on a tie, as in Myers' paper); NOWHERE when neither stays inside.
 */
function stepFrom(
  points: Int32Array,
  base: number,
  k: number,
  d: number,
  n: number,
  m: number,
): number {
  const fromDown = k !== d ? points[base + k + 1] : -1;
  const fromAcross = k !== -d ? points[base + k - 1] : -1;
  const downFits = fromDown >= 0 && fromDown - k <= m;
  const acrossFits = fromAcross >= 0 && fromAcross + 1 <= n;
  if (downFits && (!acrossFits || fromAcross < fromDown)) return DOWN;
  return acrossFits ? ACROSS : NOWHERE;
}

/** The x where that step lands. */
function stepX(points: Int32Array, base: number, k: number, step: number): number {
  return step === DOWN ? points[base + k + 1] : points[base + k - 1] + 1;
}

/** The matched pairs of the edit script whose furthest points are `trace`, from its end back. */
function retrace(trace: Int32Array[], start: number, n: number, m: number): IndexPair[] {
  const pairs: IndexPair[] = [];
  let x = n;
  let y = m;
  // trace[d - 1] holds distance d - 1, diagonal k at k + d - 1
  for (let d = trace.length; d > 0; d--) {
    const k = x - y;
    const step = stepFrom(trace[d - 1], d - 1, k, d, n, m);
    const startX = stepX(trace[d - 1], d - 1, k, step);
    // the diagonal run after the step: matched lines
    while (x > startX) {
      x--;
      y--;
      pairs.push([start + x, start + y]);
    }
    if (step === DOWN) y--;
    else x--;
  }
  while (x > 0 && y > 0) {
    x--;
    y--;
    pairs.push([start + x, start + y]);
  }
  pairs.reverse();
  return pairs;
}

/**
 * Anchors for inputs too large for the LCS table (patience diff): signatures
 * that occur exactly once on each side, kept in the longest run that is
 * increasing on both sides.
 */
function uniqueAnchors(
  a: Int32Array,
  b: Int32Array,
  distinct: number,
  start: number,
  endA: number,
  endB: number,
): IndexPair[] {
  const countA = new Int32Array(distinct);
  const countB = new Int32Array(distinct);
  const placeInB = new Int32Array(distinct);
  for (let i = start; i <= endA; i++) countA[a[i]]++;
  for (let j = start; j <= endB; j++) {
    countB[b[j]]++;
    placeInB[b[j]] = j;
  }
  const candidates: IndexPair[] = [];
  for (let i = start; i <= endA; i++)
    if (countA[a[i]] === 1 && countB[a[i]] === 1) candidates.push([i, placeInB[a[i]]]);
  return longestIncreasing(candidates);
}

/** The longest subsequence of `pairs` (increasing in the old index) that also increases in the new one. */
function longestIncreasing(pairs: IndexPair[]): IndexPair[] {
  const tails: number[] = [];
  const previous: number[] = Array.from({ length: pairs.length }, () => -1);
  for (let k = 0; k < pairs.length; k++) {
    let lo = 0;
    let hi = tails.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (pairs[tails[mid]][1] < pairs[k][1]) lo = mid + 1;
      else hi = mid;
    }
    if (lo > 0) previous[k] = tails[lo - 1];
    tails[lo] = k;
  }
  const result: IndexPair[] = [];
  for (let k = tails.length ? tails[tails.length - 1] : -1; k >= 0; k = previous[k])
    result.push(pairs[k]);
  result.reverse();
  return result;
}

function deleted(a: number): AlignPair {
  return { a, b: null, kind: 'deleted' };
}

function inserted(b: number): AlignPair {
  return { a: null, b, kind: 'inserted' };
}

/** The signatures and the options an alignment's gaps are paired with. */
interface GapContext {
  a: Int32Array;
  b: Int32Array;
  opts: AlignOptions;
  budget: AlignBudget;
  out: AlignPair[];
}

/**
 * Pair the elements of one gap between anchors, old [fromA, toA) and new
 * [fromB, toB). Identical elements at either end of the gap pair up as they
 * are (the empty rows between two rows that hold something, most often), and
 * what is left between them is paired by similarity.
 */
function alignGap(gap: GapContext, fromA: number, toA: number, fromB: number, toB: number): void {
  const { a, b, out } = gap;
  let headA = fromA;
  let headB = fromB;
  while (headA < toA && headB < toB && a[headA] === b[headB]) {
    headA++;
    headB++;
  }
  let tailA = toA;
  let tailB = toB;
  while (tailA > headA && tailB > headB && a[tailA - 1] === b[tailB - 1]) {
    tailA--;
    tailB--;
  }
  for (let k = 0; k < headA - fromA; k++) out.push({ a: fromA + k, b: fromB + k, kind: 'exact' });
  // trimming the same number from both sides keeps an equal-size gap equal
  const threshold =
    toA - fromA === toB - fromB
      ? (gap.opts.equalGapThreshold ?? gap.opts.threshold ?? DEFAULT_THRESHOLD)
      : (gap.opts.threshold ?? DEFAULT_THRESHOLD);
  pairBySimilarity(gap, headA, tailA, headB, tailB, threshold);
  for (let k = 0; k < toA - tailA; k++) out.push({ a: tailA + k, b: tailB + k, kind: 'exact' });
}

/** What filling the similarity table of a gap costs, in similarity work. */
function tableCost(
  opts: AlignOptions,
  fromA: number,
  toA: number,
  fromB: number,
  toB: number,
): number {
  const n = toA - fromA;
  const m = toB - fromB;
  let weightA = 0;
  let weightB = 0;
  for (let i = fromA; i < toA; i++) weightA += opts.weightA?.(i) ?? 1;
  for (let j = fromB; j < toB; j++) weightB += opts.weightB?.(j) ?? 1;
  return n * m * CALL_COST + m * weightA + n * weightB;
}

/**
 * Where a gap too large to pair by similarity has its extra lines (old lines
 * when it has more of them, new ones otherwise): the lines before them pair
 * from the gap's start, those after from its end. Without AlignOptions.alike
 * they go last, as the lines pair from the start; with it, where the most
 * pairs are alike (the first such place). A sheet whose every row changed
 * (a range down the sheet ends a row sooner) is one such gap, and a row
 * deleted from it read as its last row deleted (the real-file run).
 */
function splitAt(opts: AlignOptions, fromA: number, n: number, fromB: number, m: number): number {
  const overlap = Math.min(n, m);
  const { alike } = opts;
  if (!alike || n === m || Math.max(n, m) > MAX_SLIDE) return overlap;
  const extraA = n - overlap;
  const extraB = m - overlap;
  // pairs from the end: k-th of the overlap is old fromA + extraA + k with new fromB + extraB + k
  let score = 0;
  for (let k = 0; k < overlap; k++) if (alike(fromA + extraA + k, fromB + extraB + k)) score++;
  let best = 0;
  let bestScore = score;
  for (let k = 0; k < overlap; k++) {
    // the k-th pair moves from the end's pairing to the start's
    score +=
      (alike(fromA + k, fromB + k) ? 1 : 0) -
      (alike(fromA + extraA + k, fromB + extraB + k) ? 1 : 0);
    if (score > bestScore) {
      bestScore = score;
      best = k + 1;
    }
  }
  // a tie with pairing from the start keeps that, as before
  let fromStart = 0;
  for (let k = 0; k < overlap; k++) if (alike(fromA + k, fromB + k)) fromStart++;
  return fromStart >= bestScore ? overlap : best;
}

/** Pair old [fromA, toA) with new [fromB, toB) by similarity, or by position past the budget. */
function pairBySimilarity(
  gap: GapContext,
  fromA: number,
  toA: number,
  fromB: number,
  toB: number,
  threshold: number,
): void {
  const { opts, budget, out } = gap;
  const n = toA - fromA;
  const m = toB - fromB;
  if (n === 0 || m === 0) {
    for (let i = fromA; i < toA; i++) out.push(deleted(i));
    for (let j = fromB; j < toB; j++) out.push(inserted(j));
    return;
  }
  // one element on each side: the table would only compare them, as pairing by position does
  const single = n === 1 && m === 1;
  if (
    single ||
    n * m > MAX_GAP_TABLE ||
    !budget.takeSimilarity(tableCost(opts, fromA, toA, fromB, toB))
  ) {
    if (!single) budget.coarseGaps++;
    const overlap = Math.min(n, m);
    const split = single ? overlap : splitAt(opts, fromA, n, fromB, m);
    const byPosition = (a: number, b: number): void => {
      if (opts.similarity(a, b) >= threshold) {
        out.push({ a, b, kind: 'similar' });
      } else {
        out.push(deleted(a));
        out.push(inserted(b));
      }
    };
    for (let k = 0; k < split; k++) byPosition(fromA + k, fromB + k);
    for (let k = split; k < split + n - overlap; k++) out.push(deleted(fromA + k));
    for (let k = split; k < split + m - overlap; k++) out.push(inserted(fromB + k));
    // past the lines left over, the rest pair from the gap's end
    for (let k = split; k < overlap; k++)
      byPosition(fromA + n - overlap + k, fromB + m - overlap + k);
    return;
  }
  // best[i][j]: the largest total similarity pairing a[i..] with b[j..]; the
  // similarities themselves are not kept, only those on the path are asked again
  const width = m + 1;
  const best = new Float64Array((n + 1) * width);
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      const s = opts.similarity(fromA + i, fromB + j);
      const diagonal = s >= threshold ? best[(i + 1) * width + j + 1] + s : -1;
      best[i * width + j] = Math.max(diagonal, best[(i + 1) * width + j], best[i * width + j + 1]);
    }
  }
  let i = 0;
  let j = 0;
  while (i < n && j < m) {
    const s = opts.similarity(fromA + i, fromB + j);
    const pairedHere =
      Math.abs(best[i * width + j] - (best[(i + 1) * width + j + 1] + s)) < EPSILON;
    if (s >= threshold && pairedHere) {
      out.push({ a: fromA + i, b: fromB + j, kind: 'similar' });
      i++;
      j++;
    } else if (best[(i + 1) * width + j] >= best[i * width + j + 1]) {
      out.push(deleted(fromA + i));
      i++;
    } else {
      out.push(inserted(fromB + j));
      j++;
    }
  }
  for (; i < n; i++) out.push(deleted(fromA + i));
  for (; j < m; j++) out.push(inserted(fromB + j));
}

/**
 * `anchors` (flat old, new pairs) without each displaced run: one whose
 * offset (new index less old) differs from the offsets of the runs on both
 * sides of it by at least its own length, each of whose lines is wholly like
 * (similarity 1) the line one of those offsets would pair it with, where the gap it sits in is
 * small enough to pair by similarity (see AlignOptions.uncross).
 */
function uncrossed(
  anchors: number[],
  lengthA: number,
  lengthB: number,
  opts: AlignOptions,
): number[] {
  // each line of the run is wholly like the line its neighbours' pairing would give it (similarity
  // 1): a coincidence, not a line moved (a record sorted elsewhere differs, if only in its amount)
  const threshold = 1 - EPSILON;
  const fits = (first: number, size: number, offsets: number[]): boolean => {
    for (let k = first; k < first + 2 * size; k += 2) {
      const i = anchors[k];
      const like = offsets.some((offset) => {
        const j = i + offset;
        return j >= 0 && j < lengthB && opts.similarity(i, j) >= threshold;
      });
      if (!like) return false;
    }
    return true;
  };
  // runs of consecutive pairs: [first index into anchors, pairs in the run]
  const runs: Array<[number, number]> = [];
  for (let k = 0; k < anchors.length; k += 2) {
    const last = runs.at(-1);
    if (
      last &&
      anchors[k] === anchors[last[0] + 2 * last[1] - 2] + 1 &&
      anchors[k + 1] === anchors[last[0] + 2 * last[1] - 1] + 1
    )
      last[1]++;
    else runs.push([k, 1]);
  }
  const dropped = new Set<number>();
  // the last kept run: where it ended on each side, and its offset
  let endA = 0;
  let endB = 0;
  let before = 0;
  for (let r = 0; r < runs.length; r++) {
    const [first, size] = runs[r];
    const offset = anchors[first + 1] - anchors[first];
    const next = runs[r + 1];
    const after = next ? anchors[next[0] + 1] - anchors[next[0]] : lengthB - lengthA;
    const toA = next ? anchors[next[0]] : lengthA;
    const toB = next ? anchors[next[0] + 1] : lengthB;
    const displaced =
      Math.abs(offset - before) >= size &&
      Math.abs(offset - after) >= size &&
      (toA - endA) * (toB - endB) <= MAX_GAP_TABLE &&
      fits(first, size, [before, after]);
    if (displaced) {
      dropped.add(r);
      continue;
    }
    endA = anchors[first + 2 * size - 2] + 1;
    endB = anchors[first + 2 * size - 1] + 1;
    before = offset;
  }
  if (!dropped.size) return anchors;
  const out: number[] = [];
  runs.forEach(([first, size], r) => {
    if (!dropped.has(r)) for (let k = first; k < first + 2 * size; k++) out.push(anchors[k]);
  });
  return out;
}

export function alignSequences(sigA: string[], sigB: string[], opts: AlignOptions): AlignPair[] {
  const budget = opts.budget ?? new AlignBudget();
  const { a, b, distinct, ids } = intern(sigA, sigB);
  const gap: GapContext = { a, b, opts, budget, out: [] };
  let gapStartA = 0;
  let gapStartB = 0;
  const blank = opts.blank === undefined ? undefined : ids.get(opts.blank);
  const anchors =
    blank === undefined
      ? lcsPairs(a, b, distinct, budget)
      : lcsPairs(apart(a, blank, distinct), apart(b, blank, distinct + 1), distinct + 2, budget);
  const kept = opts.uncross ? uncrossed(anchors, a.length, b.length, opts) : anchors;
  for (let k = 0; k < kept.length; k += 2) {
    const i = kept[k];
    const j = kept[k + 1];
    alignGap(gap, gapStartA, i, gapStartB, j);
    gap.out.push({ a: i, b: j, kind: 'exact' });
    gapStartA = i + 1;
    gapStartB = j + 1;
  }
  alignGap(gap, gapStartA, a.length, gapStartB, b.length);
  return opts.alike ? slid(gap.out, a, b, opts.alike) : gap.out;
}

/**
 * `out` with each block of deletions only, or insertions only, between exact
 * pairs slid, among the places where as many lines pair exactly, to the one
 * where most of the pairs around it are `alike`; the first such place nearest
 * where it was. Pairs are listed old-and-new in order, so a block and the
 * exact pairs it slides over are next to each other in `out`.
 */
function slid(
  out: AlignPair[],
  a: Int32Array,
  b: Int32Array,
  alike: (i: number, j: number) => boolean,
): AlignPair[] {
  for (let p = 0; p < out.length; p++) {
    const kind = out[p].kind;
    if (kind !== 'deleted' && kind !== 'inserted') continue;
    let q = p;
    while (q < out.length && out[q].kind === kind) q++;
    slideBlock(out, p, q, kind === 'deleted' ? 'a' : 'b', a, b, alike);
    p = q - 1;
  }
  return out;
}

/** Slide the block out[p, q) (deletions when `side` is 'a', insertions when 'b'); see `slid`. */
function slideBlock(
  out: AlignPair[],
  p: number,
  q: number,
  side: 'a' | 'b',
  a: Int32Array,
  b: Int32Array,
  alike: (i: number, j: number) => boolean,
): void {
  const other = side === 'a' ? 'b' : 'a';
  const sig = side === 'a' ? a : b;
  const size = q - p;
  const x = out[p][side] as number; // the block's lines on its own side: [x, x + size)
  const y = x + size;
  // the other side's line the block sits before
  const j =
    q < out.length && out[q].kind === 'exact'
      ? (out[q][other] as number)
      : p > 0 && out[p - 1].kind === 'exact'
        ? (out[p - 1][other] as number) + 1
        : undefined;
  if (j === undefined) return;
  // the exact pairs before the block, one more each step up, and after it, each where it would be
  const exactAt = (k: number, at: number, there: number): boolean =>
    k >= 0 &&
    k < out.length &&
    out[k].kind === 'exact' &&
    out[k][side] === at &&
    out[k][other] === there;
  let up = 0;
  while (
    up < MAX_SLIDE &&
    exactAt(p - up - 1, x - up - 1, j - up - 1) &&
    sig[x - up - 1] === sig[y - up - 1]
  )
    up++;
  let down = 0;
  while (
    down < MAX_SLIDE &&
    exactAt(q + down, y + down, j + down) &&
    sig[x + down] === sig[y + down]
  )
    down++;
  if (!up && !down) return;
  // lines above the block pair at one offset, below it at another
  const before = j - x;
  const after = j - y;
  const pairAlike = (line: number, offset: number): number => {
    const there = line + offset;
    return (side === 'a' ? alike(line, there) : alike(there, line)) ? 1 : 0;
  };
  // the block at x + t: lines [x - up, x + t) pair before it, [y + t, y + down) after it;
  // at t = -up every line pairs after it
  let score = 0;
  for (let line = y - up; line < y + down; line++) score += pairAlike(line, after);
  let best = 0;
  let bestScore = -1;
  for (let t = -up; t <= down; t++) {
    if (t > -up) {
      // the block moved down a line: x + t - 1 now pairs before it, y + t - 1 no longer after it
      score += pairAlike(x + t - 1, before) - pairAlike(y + t - 1, after);
    }
    if (score > bestScore || (score === bestScore && Math.abs(t) < Math.abs(best))) {
      bestScore = score;
      best = t;
    }
  }
  if (best === 0) return;
  const pair = (line: number, offset: number): AlignPair =>
    side === 'a'
      ? { a: line, b: line + offset, kind: 'exact' }
      : { a: line + offset, b: line, kind: 'exact' };
  const gone = (line: number): AlignPair => (side === 'a' ? deleted(line) : inserted(line));
  const placed: AlignPair[] = [];
  for (let line = x - up; line < x + best; line++) placed.push(pair(line, before));
  for (let line = x + best; line < y + best; line++) placed.push(gone(line));
  for (let line = y + best; line < y + down; line++) placed.push(pair(line, after));
  out.splice(p - up, size + up + down, ...placed);
}

/** Multiset Jaccard similarity between two bags of strings. */
export function bagSimilarity(a: string[], b: string[]): number {
  if (!a.length && !b.length) return 1;
  const remaining = new Map<string, number>();
  for (const item of a) remaining.set(item, (remaining.get(item) ?? 0) + 1);
  let shared = 0;
  for (const item of b) {
    const count = remaining.get(item) ?? 0;
    if (count > 0) {
      shared++;
      remaining.set(item, count - 1);
    }
  }
  return shared / (a.length + b.length - shared);
}

/**
 * Multiset Jaccard similarity between two bags given as sorted arrays of
 * numbers (the same number for the same item): `bagSimilarity` without a map,
 * for bags compared many times.
 */
export function sortedBagSimilarity(a: ArrayLike<number>, b: ArrayLike<number>): number {
  if (!a.length && !b.length) return 1;
  let shared = 0;
  let i = 0;
  let j = 0;
  while (i < a.length && j < b.length) {
    if (a[i] === b[j]) {
      shared++;
      i++;
      j++;
    } else if (a[i] < b[j]) i++;
    else j++;
  }
  return shared / (a.length + b.length - shared);
}
