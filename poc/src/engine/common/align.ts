/**
 * Generic sequence alignment used for spreadsheet rows/columns and document paragraphs.
 *
 * Two passes:
 *  1. exact anchors: longest common subsequence over strong signatures (hashes);
 *  2. inside each gap between anchors, pair up elements by similarity
 *     (Needleman–Wunsch style DP that maximises total similarity, gaps free).
 * Unpaired old elements are deletions, unpaired new elements are insertions.
 */

export interface AlignPair {
  a: number | null; // index in old sequence (0-based)
  b: number | null; // index in new sequence (0-based)
  /** exact = identical signature, similar = paired by similarity */
  kind: 'exact' | 'similar' | 'deleted' | 'inserted';
}

export interface AlignOptions {
  /** Similarity in [0,1] between old[i] and new[j] (only called inside gaps). */
  similarity: (i: number, j: number) => number;
  /** Minimum similarity to pair two elements in an unequal-size gap. */
  threshold?: number;
  /** Minimum similarity to pair elements when a gap has equal sizes on both sides. */
  equalGapThreshold?: number;
}

/** LCS of two string arrays; returns index pairs. Trims common prefix/suffix first. */
export function lcsPairs(a: string[], b: string[]): Array<[number, number]> {
  let start = 0;
  while (start < a.length && start < b.length && a[start] === b[start]) start++;
  let endA = a.length - 1, endB = b.length - 1;
  while (endA >= start && endB >= start && a[endA] === b[endB]) { endA--; endB--; }
  const pairs: Array<[number, number]> = [];
  for (let i = 0; i < start; i++) pairs.push([i, i]);
  const n = endA - start + 1, m = endB - start + 1;
  if (n > 0 && m > 0) {
    if (n * m <= 6_000_000) {
      const w = m + 1;
      const dp = new Uint32Array((n + 1) * (m + 1));
      for (let i = n - 1; i >= 0; i--)
        for (let j = m - 1; j >= 0; j--)
          dp[i * w + j] = a[start + i] === b[start + j]
            ? dp[(i + 1) * w + j + 1] + 1
            : Math.max(dp[(i + 1) * w + j], dp[i * w + j + 1]);
      let i = 0, j = 0;
      while (i < n && j < m) {
        if (a[start + i] === b[start + j]) { pairs.push([start + i, start + j]); i++; j++; }
        else if (dp[(i + 1) * w + j] >= dp[i * w + j + 1]) i++;
        else j++;
      }
    } else {
      // Large inputs: patience-style anchors on unique signatures.
      const countA = new Map<string, number>(), countB = new Map<string, number>();
      for (let i = start; i <= endA; i++) countA.set(a[i], (countA.get(a[i]) ?? 0) + 1);
      for (let j = start; j <= endB; j++) countB.set(b[j], (countB.get(b[j]) ?? 0) + 1);
      const posB = new Map<string, number>();
      for (let j = start; j <= endB; j++) if (countB.get(b[j]) === 1) posB.set(b[j], j);
      const cand: Array<[number, number]> = [];
      for (let i = start; i <= endA; i++)
        if (countA.get(a[i]) === 1 && posB.has(a[i])) cand.push([i, posB.get(a[i])!]);
      // LIS on j
      const tails: number[] = [], prev: number[] = new Array(cand.length).fill(-1);
      for (let k = 0; k < cand.length; k++) {
        let lo = 0, hi = tails.length;
        while (lo < hi) { const mid = (lo + hi) >> 1; if (cand[tails[mid]][1] < cand[k][1]) lo = mid + 1; else hi = mid; }
        if (lo > 0) prev[k] = tails[lo - 1];
        tails[lo] = k;
      }
      const lis: Array<[number, number]> = [];
      for (let k = tails.length ? tails[tails.length - 1] : -1; k >= 0; k = prev[k]) lis.unshift(cand[k]);
      pairs.push(...lis);
    }
  }
  for (let i = endA + 1, j = endB + 1; i < a.length; i++, j++) pairs.push([i, j]);
  return pairs;
}

/** Pair elements of a gap by similarity. Returns pairs of absolute indices. */
function alignGap(
  aIdx: number[], bIdx: number[], opts: AlignOptions,
): Array<[number | null, number | null, number]> {
  const n = aIdx.length, m = bIdx.length;
  const out: Array<[number | null, number | null, number]> = [];
  if (n === 0) { for (const j of bIdx) out.push([null, j, 0]); return out; }
  if (m === 0) { for (const i of aIdx) out.push([i, null, 0]); return out; }
  const threshold = n === m ? (opts.equalGapThreshold ?? opts.threshold ?? 0.5) : (opts.threshold ?? 0.5);
  if (n * m > 250_000) {
    // too large: positional pairing for the overlap, rest inserted/deleted
    const k = Math.min(n, m);
    for (let x = 0; x < k; x++) {
      const s = opts.similarity(aIdx[x], bIdx[x]);
      if (s >= threshold) out.push([aIdx[x], bIdx[x], s]);
      else { out.push([aIdx[x], null, 0]); out.push([null, bIdx[x], 0]); }
    }
    for (let x = k; x < n; x++) out.push([aIdx[x], null, 0]);
    for (let x = k; x < m; x++) out.push([null, bIdx[x], 0]);
    return out;
  }
  const sim = new Float64Array(n * m);
  for (let i = 0; i < n; i++) for (let j = 0; j < m; j++) sim[i * m + j] = opts.similarity(aIdx[i], bIdx[j]);
  const w = m + 1;
  const dp = new Float64Array((n + 1) * (m + 1));
  for (let i = n - 1; i >= 0; i--)
    for (let j = m - 1; j >= 0; j--) {
      const s = sim[i * m + j];
      const diag = s >= threshold ? dp[(i + 1) * w + j + 1] + s : -1;
      dp[i * w + j] = Math.max(diag, dp[(i + 1) * w + j], dp[i * w + j + 1]);
    }
  let i = 0, j = 0;
  const eps = 1e-12;
  while (i < n && j < m) {
    const s = sim[i * m + j];
    if (s >= threshold && Math.abs(dp[i * w + j] - (dp[(i + 1) * w + j + 1] + s)) < eps) {
      out.push([aIdx[i], bIdx[j], s]); i++; j++;
    } else if (dp[(i + 1) * w + j] >= dp[i * w + j + 1]) { out.push([aIdx[i], null, 0]); i++; }
    else { out.push([null, bIdx[j], 0]); j++; }
  }
  for (; i < n; i++) out.push([aIdx[i], null, 0]);
  for (; j < m; j++) out.push([null, bIdx[j], 0]);
  return out;
}

export function alignSequences(sigA: string[], sigB: string[], opts: AlignOptions): AlignPair[] {
  const anchors = lcsPairs(sigA, sigB);
  const result: AlignPair[] = [];
  let pa = 0, pb = 0;
  const flushGap = (ea: number, eb: number) => {
    const aIdx: number[] = [], bIdx: number[] = [];
    for (let i = pa; i < ea; i++) aIdx.push(i);
    for (let j = pb; j < eb; j++) bIdx.push(j);
    for (const [x, y] of alignGap(aIdx, bIdx, opts)) {
      result.push({ a: x, b: y, kind: x === null ? 'inserted' : y === null ? 'deleted' : 'similar' });
    }
  };
  for (const [i, j] of anchors) {
    flushGap(i, j);
    result.push({ a: i, b: j, kind: 'exact' });
    pa = i + 1; pb = j + 1;
  }
  flushGap(sigA.length, sigB.length);
  return result;
}

/** Multiset Jaccard similarity between two bags of strings. */
export function bagSimilarity(a: string[], b: string[]): number {
  if (!a.length && !b.length) return 1;
  const ca = new Map<string, number>();
  for (const x of a) ca.set(x, (ca.get(x) ?? 0) + 1);
  let inter = 0;
  for (const x of b) {
    const v = ca.get(x) ?? 0;
    if (v > 0) { inter++; ca.set(x, v - 1); }
  }
  return inter / (a.length + b.length - inter);
}
