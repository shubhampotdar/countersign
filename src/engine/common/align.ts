/**
 * Generic sequence alignment used for spreadsheet rows/columns and document paragraphs.
 *
 * Two passes:
 *  1. exact anchors: longest common subsequence over strong signatures (hashes);
 *  2. inside each gap between anchors, pair up elements by similarity
 *     (Needleman–Wunsch style DP that maximises total similarity, gaps free).
 * Unpaired old elements are deletions, unpaired new elements are insertions.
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
}

/** Pairing threshold when the caller sets none: more alike than not. */
const DEFAULT_THRESHOLD = 0.5;

/**
 * Largest LCS table (old length x new length) built exactly. The table is a
 * Uint32Array, so this caps it at 24 MB; larger inputs are anchored on
 * signatures that occur once on each side instead.
 */
const MAX_LCS_TABLE = 6_000_000;

/**
 * Largest gap (old length x new length) paired through the similarity table.
 * Each entry costs one call to the caller's similarity function, which for
 * rows compares every aligned column, so bigger gaps are paired by position.
 */
const MAX_GAP_TABLE = 250_000;

/** Tolerance when retracing the similarity table, which holds floating-point sums. */
const EPSILON = 1e-12;

/** Pairs of indices whose elements are identical, in increasing order on both sides. */
type IndexPair = [number, number];

/** LCS of two string arrays; returns index pairs. Trims common prefix/suffix first. */
function lcsPairs(a: string[], b: string[]): IndexPair[] {
  let start = 0;
  while (start < a.length && start < b.length && a[start] === b[start]) start++;
  let endA = a.length - 1;
  let endB = b.length - 1;
  while (endA >= start && endB >= start && a[endA] === b[endB]) {
    endA--;
    endB--;
  }
  const pairs: IndexPair[] = [];
  for (let i = 0; i < start; i++) pairs.push([i, i]);
  const middleA = endA - start + 1;
  const middleB = endB - start + 1;
  if (middleA > 0 && middleB > 0) {
    const middle =
      middleA * middleB <= MAX_LCS_TABLE
        ? exactLcs(a, b, start, endA, endB)
        : uniqueAnchors(a, b, start, endA, endB);
    for (const pair of middle) pairs.push(pair);
  }
  const suffixShift = endB - endA;
  for (let i = endA + 1; i < a.length; i++) pairs.push([i, i + suffixShift]);
  return pairs;
}

/** The longest common subsequence of a[start..endA] and b[start..endB], from the full table. */
function exactLcs(
  a: string[],
  b: string[],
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
 * Anchors for inputs too large for the LCS table (patience diff): signatures
 * that occur exactly once on each side, kept in the longest run that is
 * increasing on both sides.
 */
function uniqueAnchors(
  a: string[],
  b: string[],
  start: number,
  endA: number,
  endB: number,
): IndexPair[] {
  const countA = countOccurrences(a, start, endA);
  const countB = countOccurrences(b, start, endB);
  const uniqueInB = new Map<string, number>();
  for (let j = start; j <= endB; j++) if (countB.get(b[j]) === 1) uniqueInB.set(b[j], j);
  const candidates: IndexPair[] = [];
  for (let i = start; i <= endA; i++) {
    const j = uniqueInB.get(a[i]);
    if (countA.get(a[i]) === 1 && j !== undefined) candidates.push([i, j]);
  }
  return longestIncreasing(candidates);
}

function countOccurrences(items: string[], from: number, to: number): Map<string, number> {
  const counts = new Map<string, number>();
  for (let i = from; i <= to; i++) counts.set(items[i], (counts.get(items[i]) ?? 0) + 1);
  return counts;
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

/** Pair the elements of one gap between anchors by similarity. Indices are absolute. */
function alignGap(aIdx: number[], bIdx: number[], opts: AlignOptions): AlignPair[] {
  const n = aIdx.length;
  const m = bIdx.length;
  if (n === 0) return bIdx.map((b) => inserted(b));
  if (m === 0) return aIdx.map((a) => deleted(a));
  const threshold =
    n === m
      ? (opts.equalGapThreshold ?? opts.threshold ?? DEFAULT_THRESHOLD)
      : (opts.threshold ?? DEFAULT_THRESHOLD);
  const out: AlignPair[] = [];
  if (n * m > MAX_GAP_TABLE) {
    const overlap = Math.min(n, m);
    for (let k = 0; k < overlap; k++) {
      if (opts.similarity(aIdx[k], bIdx[k]) >= threshold) {
        out.push({ a: aIdx[k], b: bIdx[k], kind: 'similar' });
      } else {
        out.push(deleted(aIdx[k]));
        out.push(inserted(bIdx[k]));
      }
    }
    for (let k = overlap; k < n; k++) out.push(deleted(aIdx[k]));
    for (let k = overlap; k < m; k++) out.push(inserted(bIdx[k]));
    return out;
  }
  const similarity = new Float64Array(n * m);
  for (let i = 0; i < n; i++)
    for (let j = 0; j < m; j++) similarity[i * m + j] = opts.similarity(aIdx[i], bIdx[j]);
  // best[i][j]: the largest total similarity pairing a[i..] with b[j..]
  const width = m + 1;
  const best = new Float64Array((n + 1) * width);
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      const s = similarity[i * m + j];
      const diagonal = s >= threshold ? best[(i + 1) * width + j + 1] + s : -1;
      best[i * width + j] = Math.max(diagonal, best[(i + 1) * width + j], best[i * width + j + 1]);
    }
  }
  let i = 0;
  let j = 0;
  while (i < n && j < m) {
    const s = similarity[i * m + j];
    const pairedHere =
      Math.abs(best[i * width + j] - (best[(i + 1) * width + j + 1] + s)) < EPSILON;
    if (s >= threshold && pairedHere) {
      out.push({ a: aIdx[i], b: bIdx[j], kind: 'similar' });
      i++;
      j++;
    } else if (best[(i + 1) * width + j] >= best[i * width + j + 1]) {
      out.push(deleted(aIdx[i]));
      i++;
    } else {
      out.push(inserted(bIdx[j]));
      j++;
    }
  }
  for (; i < n; i++) out.push(deleted(aIdx[i]));
  for (; j < m; j++) out.push(inserted(bIdx[j]));
  return out;
}

function indicesBetween(from: number, to: number): number[] {
  const out: number[] = [];
  for (let i = from; i < to; i++) out.push(i);
  return out;
}

export function alignSequences(sigA: string[], sigB: string[], opts: AlignOptions): AlignPair[] {
  const result: AlignPair[] = [];
  let gapStartA = 0;
  let gapStartB = 0;
  const flushGap = (gapEndA: number, gapEndB: number): void => {
    const gap = alignGap(
      indicesBetween(gapStartA, gapEndA),
      indicesBetween(gapStartB, gapEndB),
      opts,
    );
    for (const pair of gap) result.push(pair);
  };
  for (const [i, j] of lcsPairs(sigA, sigB)) {
    flushGap(i, j);
    result.push({ a: i, b: j, kind: 'exact' });
    gapStartA = i + 1;
    gapStartB = j + 1;
  }
  flushGap(sigA.length, sigB.length);
  return result;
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
