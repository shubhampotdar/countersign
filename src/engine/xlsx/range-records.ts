/**
 * A range as the records it covers (the seventeenth review, must 1). A
 * range moved through a side's rows by its two ends alone (formula.ts
 * `rangeStart`, `rangeEnd`) loses records: Main inserts a record next to the
 * last row of a footer's SUM and the draft deletes that row, and the merged
 * SUM ends at the row before, without Main's record; a sort or a move puts
 * an end row elsewhere, and the range follows it. Here a formula all three
 * versions hold in one shape, which each side changed only by moving,
 * inserting and deleting the rows its ranges cover, is written in the merged
 * file with each range covering every row any version's range covered there
 * (the rows a side inserted inside its own range included; the rows a side
 * deleted are not in the merged file).
 *
 * A side's range is that side's moving of the starting point's when every
 * row of the starting point's range the side kept is inside the side's
 * range, and every row of the side's range is one of those or one the side
 * inserted. Anything else (a range made longer over existing rows, or
 * shorter) is an edit, and the merge treats it as one.
 */
import {
  lookupAnyCase,
  refText,
  scanRefs,
  transformRef,
  type AxisMap,
  type RefToken,
  type TransformLookup,
} from './formula';

/** A version's formula and the sheet it is on there. */
export interface RangeVersion {
  formula: string;
  sheet: string;
}

/** Rows in a block of the index: a range's least and most mapped row are read block by block. */
const BLOCK = 256;

/**
 * One axis map read as records: where each position goes, how many of a
 * span survive, which positions of the result came from a position (and not
 * from an insertion), and the least and most position a span maps to.
 * Built once per map, to the positions asked for, and grown when needed.
 */
class RowIndex {
  /** to[r]: where position r goes, 0 when deleted (1-based; to[0] unused) */
  private to = new Int32Array(1);
  /** survived[r]: how many of positions 1..r survive */
  private survived = new Int32Array(1);
  /** from[s]: how many positions 1..s of the result came from one of the map's */
  private from = new Int32Array(1);
  /** back[x]: the position that goes to x, 0 when none */
  private back = new Int32Array(1);
  private least = new Int32Array(0);
  private most = new Int32Array(0);
  private size = 0;

  constructor(private readonly rows: AxisMap) {}

  /** The index over at least positions 1..n. */
  private grow(n: number): void {
    if (n <= this.size) return;
    const size = Math.max(n, this.rows.extent + 1, this.size * 2);
    const to = new Int32Array(size + 1);
    const survived = new Int32Array(size + 1);
    let top = 0;
    for (let r = 1; r <= size; r++) {
      const mapped = this.rows.get(r) ?? 0;
      to[r] = mapped;
      survived[r] = survived[r - 1] + (mapped ? 1 : 0);
      if (mapped > top) top = mapped;
    }
    const hit = new Uint8Array(top + 1);
    for (let r = 1; r <= size; r++) if (to[r]) hit[to[r]] = 1;
    const from = new Int32Array(top + 1);
    for (let x = 1; x <= top; x++) from[x] = from[x - 1] + hit[x];
    const back = new Int32Array(top + 1);
    for (let r = 1; r <= size; r++) if (to[r]) back[to[r]] = r;
    const blocks = Math.ceil(size / BLOCK) + 1;
    const least = new Int32Array(blocks).fill(0x7fffffff);
    const most = new Int32Array(blocks);
    for (let r = 1; r <= size; r++) {
      if (!to[r]) continue;
      const block = Math.floor(r / BLOCK);
      if (to[r] < least[block]) least[block] = to[r];
      if (to[r] > most[block]) most[block] = to[r];
    }
    Object.assign(this, { to, survived, from, back, least, most, size });
  }

  /** The position that goes to x, or undefined when x is no position's (one inserted). */
  origin(x: number): number | undefined {
    this.grow(x);
    if (x >= this.back.length) this.grow(this.size * 2);
    return x < this.back.length && this.back[x] ? this.back[x] : undefined;
  }

  /** How many of positions a..b survive. */
  surviving(a: number, b: number): number {
    this.grow(b);
    return this.survived[b] - this.survived[a - 1];
  }

  /** How many positions lo..hi of the result came from one of the map's positions. */
  arrived(lo: number, hi: number): number {
    this.grow(hi);
    const top = this.from.length - 1;
    const at = (x: number) => this.from[Math.min(x, top)];
    // past the last position mapped to, every position comes from the tail, shifted
    const beyond = Math.max(0, hi - Math.max(top, lo - 1));
    return at(hi) - at(lo - 1) + beyond;
  }

  /** The least and most position a..b maps to, or null when none survives. */
  hull(a: number, b: number): readonly [number, number] | null {
    this.grow(b);
    let least = 0x7fffffff;
    let most = 0;
    const one = (r: number) => {
      const x = this.to[r];
      if (!x) return;
      if (x < least) least = x;
      if (x > most) most = x;
    };
    let r = a;
    for (; r <= b && r % BLOCK; r++) one(r);
    for (; r + BLOCK - 1 <= b; r += BLOCK) {
      const block = r / BLOCK;
      if (this.least[block] < least) least = this.least[block];
      if (this.most[block] > most) most = this.most[block];
    }
    for (; r <= b; r++) one(r);
    return most ? [least, most] : null;
  }
}

const indices = new WeakMap<AxisMap, RowIndex>();

function indexOf(rows: AxisMap): RowIndex {
  let index = indices.get(rows);
  if (!index) {
    index = new RowIndex(rows);
    indices.set(rows, index);
  }
  return index;
}

/** The most rows a range may span to be read as records; a longer one is left to its ends. */
const MOST_ROWS = 1_000_000;

const multiRow = (ref: RefToken): boolean =>
  (ref.kind === 'range' || ref.kind === 'rows') && ref.r1 !== ref.r2;

/** The formula with its references taken out, to tell whether three versions are one formula. */
function skeleton(formula: string, refs: RefToken[]): string {
  let out = '';
  let pos = 0;
  for (const ref of refs) {
    out += formula.slice(pos, ref.start).replace(/\s+/g, '').toUpperCase();
    out += `¤${ref.kind}`;
    pos = ref.end;
  }
  return out + formula.slice(pos).replace(/\s+/g, '').toUpperCase();
}

/** Whether a side's reference is the starting point's moved by the side's rows, records counted as records. */
function movedOnly(
  was: RefToken,
  is: RefToken,
  wasSheet: string,
  fromBase: TransformLookup,
): boolean {
  const sheet = was.sheet ?? wasSheet;
  const transform = lookupAnyCase(fromBase, sheet);
  if (!transform || transform.newName === null) return false;
  const moved = transformRef(was, transform);
  if (!moved) return false;
  if (moved.c1 !== is.c1 || moved.c2 !== is.c2) return false;
  if (!multiRow(was)) return moved.r1 === is.r1 && moved.r2 === is.r2;
  if (was.r2 - was.r1 > MOST_ROWS || is.r2 - is.r1 > MOST_ROWS)
    return moved.r1 === is.r1 && moved.r2 === is.r2;
  const [lo, hi] = [Math.min(is.r1, is.r2), Math.max(is.r1, is.r2)];
  const index = indexOf(transform.rows);
  // every row of the starting point's range the side kept is inside the side's range
  const kept = index.hull(was.r1, was.r2);
  if (kept && (kept[0] < lo || kept[1] > hi)) return false;
  // and every row of the side's range that came from the starting point is one of them: the
  // side's range holds exactly the kept rows plus rows the side inserted
  return index.arrived(lo, hi) === index.surviving(was.r1, was.r2);
}

/**
 * The formula to write in the merged file when all three versions hold it in
 * one shape and each side changed its ranges only by its rows: Main's
 * formula moved into the merged file, each range of more than one row
 * covering the rows every version's range covers there. `written` is the
 * formula as the merge would write it otherwise (its ranges' rows are kept
 * too). Undefined when that does not hold: the merge goes on as before.
 */
export function recordRanges(input: {
  base: RangeVersion;
  main: RangeVersion;
  branch: RangeVersion;
  /** the starting point's rows to each side's */
  fromBase: { main: TransformLookup; branch: TransformLookup };
  /** each version's rows to the merged file's */
  toMerged: { base: TransformLookup; main: TransformLookup; branch: TransformLookup };
}): string | undefined {
  const { base, main, branch } = input;
  const refs = {
    base: scanRefs(base.formula),
    main: scanRefs(main.formula),
    branch: scanRefs(branch.formula),
  };
  if (!refs.base.some(multiRow)) return undefined;
  if (refs.main.length !== refs.base.length || refs.branch.length !== refs.base.length)
    return undefined;
  const shape = skeleton(base.formula, refs.base);
  if (
    skeleton(main.formula, refs.main) !== shape ||
    skeleton(branch.formula, refs.branch) !== shape
  )
    return undefined;
  for (const side of ['main', 'branch'] as const)
    for (const [i, was] of refs.base.entries()) {
      const is = refs[side][i];
      if (was.sheet?.includes(':') || is.sheet?.includes(':')) return undefined;
      if (!movedOnly(was, is, base.sheet, input.fromBase[side])) return undefined;
    }
  // Main's formula, each reference moved into the merged file; each range over the rows all three cover
  let out = '';
  let pos = 0;
  for (const [i, ref] of refs.main.entries()) {
    out += main.formula.slice(pos, ref.start);
    pos = ref.end;
    const transform = lookupAnyCase(input.toMerged.main, ref.sheet ?? main.sheet);
    if (!transform) {
      out += main.formula.slice(ref.start, ref.end);
      continue;
    }
    if (transform.newName === null) {
      out += '#REF!';
      continue;
    }
    const moved = transformRef(ref, transform);
    if (!multiRow(ref)) {
      out += moved
        ? refText(moved, ref.sheet !== undefined ? transform.newName : undefined)
        : '#REF!';
      continue;
    }
    let least = moved ? Math.min(moved.r1, moved.r2) : Infinity;
    let most = moved ? Math.max(moved.r1, moved.r2) : -Infinity;
    for (const [version, own] of [
      ['base', base.sheet],
      ['main', main.sheet],
      ['branch', branch.sheet],
    ] as const) {
      const one = refs[version][i];
      const into = lookupAnyCase(input.toMerged[version], one.sheet ?? own);
      if (!into || into.newName === null || one.r2 - one.r1 > MOST_ROWS) continue;
      const hull = indexOf(into.rows).hull(Math.min(one.r1, one.r2), Math.max(one.r1, one.r2));
      if (!hull) continue;
      least = Math.min(least, hull[0]);
      most = Math.max(most, hull[1]);
    }
    if (least === Infinity || !moved) {
      out += '#REF!';
      continue;
    }
    out += refText(
      { ...moved, r1: least, r2: most },
      ref.sheet !== undefined ? transform.newName : undefined,
    );
  }
  return out + main.formula.slice(pos);
}

/** A range's rows, least first. */
const span = (ref: RefToken): [number, number] => [
  Math.min(ref.r1, ref.r2),
  Math.max(ref.r1, ref.r2),
];

const inside = (row: number | undefined, [a, b]: [number, number]): boolean =>
  row !== undefined && row >= a && row <= b;

/** A version's formula, its sheet, and how that version's rows and columns map into the merged file. */
export interface CheckedVersion extends RangeVersion {
  toMerged: TransformLookup;
}

/**
 * The self-check's own reading of a formula whose ranges cover records
 * (independent of how the merge moved it, must 1): the merged formula has
 * the three versions' shape; each side's range is the starting point's moved
 * by that side's rows only (seen through the merged file: a record of the
 * starting point in the side's range exactly when it was in the starting
 * point's); every record either side's range covered and the merged file
 * kept is inside the merged range; and the merged range holds nothing but
 * those. `budget.left` bounds the rows read, over a whole check.
 */
/**
 * How the self-check reads a merged formula as records: `unrelated` when the
 * versions' formulas are not one formula each side moved by its rows only
 * (or too large to read); else `covered`, `missing` (a record a side's range
 * covered is outside the merged one) or `extra` (the merged range holds a
 * record neither side's did).
 */
export type RecordsRead = 'unrelated' | 'covered' | 'missing' | 'extra';

export function recordsCovered(
  merged: RangeVersion,
  versions: { base: CheckedVersion; side: CheckedVersion; other: CheckedVersion },
  budget: { left: number },
): RecordsRead {
  const { base, side, other } = versions;
  const refs = {
    merged: scanRefs(merged.formula),
    base: scanRefs(base.formula),
    side: scanRefs(side.formula),
    other: scanRefs(other.formula),
  };
  if (!refs.base.some(multiRow)) return 'unrelated';
  const shape = skeleton(base.formula, refs.base);
  for (const [name, version] of [
    ['merged', merged],
    ['side', side],
    ['other', other],
  ] as const)
    if (refs[name].length !== refs.base.length || skeleton(version.formula, refs[name]) !== shape)
      return 'unrelated';
  let found: RecordsRead = 'covered';
  for (const [i, at] of refs.merged.entries()) {
    const placed = (name: 'base' | 'side' | 'other') => {
      const ref = refs[name][i];
      if (ref.sheet?.includes(':')) return undefined;
      const transform = lookupAnyCase(versions[name].toMerged, ref.sheet ?? versions[name].sheet);
      if (!transform?.newName) return undefined;
      if (transform.newName.toLowerCase() !== (at.sheet ?? merged.sheet).toLowerCase())
        return undefined;
      return { ref, transform, index: indexOf(transform.rows) };
    };
    const [was, mine, theirs] = [placed('base'), placed('side'), placed('other')];
    if (!was || !mine || !theirs) return 'unrelated';
    const movedMine = transformRef(mine.ref, mine.transform);
    const movedTheirs = transformRef(theirs.ref, theirs.transform);
    const same = (one: RefToken | null) =>
      !!one && one.c1 === at.c1 && one.c2 === at.c2 && one.kind === at.kind;
    if (!multiRow(was.ref)) {
      const exact = (one: RefToken | null) => same(one) && one?.r1 === at.r1 && one.r2 === at.r2;
      if (!exact(movedMine) && !exact(movedTheirs)) return 'unrelated';
      continue;
    }
    if (!same(movedMine) && !same(movedTheirs)) return 'unrelated';
    const [lo, hi] = span(at);
    const ranges = { base: span(was.ref), side: span(mine.ref), other: span(theirs.ref) };
    // the rows to read: the merged range and every version's range in the merged file
    let first = lo;
    let last = hi;
    for (const [one, range] of [
      [was, ranges.base],
      [mine, ranges.side],
      [theirs, ranges.other],
    ] as const) {
      if (range[1] - range[0] > MOST_ROWS) return 'unrelated';
      const hull = one.index.hull(range[0], range[1]);
      if (!hull) continue;
      first = Math.min(first, hull[0]);
      last = Math.max(last, hull[1]);
      // every record a side's range covered, the merged file kept, is in the merged range
      if (one !== was && (hull[0] < lo || hull[1] > hi)) found = 'missing';
    }
    budget.left -= last - first + 1;
    if (budget.left < 0) return 'unrelated';
    for (let x = first; x <= last; x++) {
      const fromBase = was.index.origin(x);
      const fromMine = mine.index.origin(x);
      const fromTheirs = theirs.index.origin(x);
      const inBase = inside(fromBase, ranges.base);
      const inMine = inside(fromMine, ranges.side);
      const inTheirs = inside(fromTheirs, ranges.other);
      // each side moved the starting point's range by its rows only
      if (fromBase !== undefined && fromMine !== undefined && inMine !== inBase) return 'unrelated';
      if (fromBase !== undefined && fromTheirs !== undefined && inTheirs !== inBase)
        return 'unrelated';
      // the merged range holds only records a side's range covered
      if (x >= lo && x <= hi && !inMine && !inTheirs && found === 'covered') found = 'extra';
    }
  }
  return found;
}

/** The position of the map's source that goes to x, or undefined when none does (x was inserted). */
export function originOf(map: AxisMap, x: number): number | undefined {
  return indexOf(map).origin(x);
}
