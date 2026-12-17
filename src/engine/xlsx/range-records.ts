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
  movedRefText,
  refText,
  rewriteRefs,
  scanRefs,
  transformRef,
  type AxisMap,
  type RefToken,
  type SheetTransform,
  type TransformLookup,
} from './formula';
import { must } from '../common/must';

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
      const mapped = this.rows.record(r) ?? 0;
      to[r] = mapped;
      survived[r] = survived[r - 1] + (mapped ? 1 : 0);
      if (mapped > top) top = mapped;
    }
    const hit = new Uint8Array(top + 1);
    for (let r = 1; r <= size; r++) if (to[r]) hit[to[r]] = 1;
    const from = new Int32Array(top + 1);
    for (let x = 1; x <= top; x++) from[x] = from[x - 1] + hit[x];
    const back = new Int32Array(top + 1);
    // the first position that goes to x: one past the data, moved by the tail's shift, never
    // stands for a record moved there
    for (let r = 1; r <= size; r++) if (to[r] && !back[to[r]]) back[to[r]] = r;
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

type Version = 'base' | 'main' | 'branch';
type SideName = 'main' | 'branch';

/** The input of `recordRanges`: the three versions of one formula and how their rows map. */
export interface RecordRangesInput {
  base: RangeVersion;
  main: RangeVersion;
  branch: RangeVersion;
  /** the starting point's rows to each side's */
  fromBase: { main: TransformLookup; branch: TransformLookup };
  /** each version's rows to the merged file's */
  toMerged: { base: TransformLookup; main: TransformLookup; branch: TransformLookup };
}

/** The merged formula, and which sides edited it beyond moving its ranges by their rows. */
export interface RecordRanges {
  formula: string;
  edited: SideName[];
  /**
   * A record the other side inserted at an end a side moved (between a
   * record its range keeps and one it let go): whether the range takes it in
   * is the person's to say (the nineteenth review, minor 1). The formula is
   * the reading that takes it in.
   */
  ambiguous?: true;
  /** each such record: who inserted it, and its row on that side's sheet (the twentieth review, minor) */
  inDoubt?: InDoubt[];
}

/** A record one side inserted at the end the other side moved a range's end to. */
export interface InDoubt {
  side: SideName;
  sheet: string;
  row: number;
}

/**
 * The formula to write in the merged file, each range in it read as the
 * records it covers (the eighteenth review, must 2): where all three versions
 * hold the same references in the same order, a side's own edit of the rest
 * of the formula (a wrapper such as ROUND or *1.1, a constant) is merged as
 * text, and each range is placed independently of it. A range both sides
 * only moved by their rows covers every record any version's covered there;
 * a range one side made longer or shorter keeps that side's records, with the
 * rows the other side inserted inside the starting point's range next to a
 * record it keeps. Undefined when the references cannot be paired, both sides
 * edited the formula's text differently, or both reshaped one range
 * differently: the merge goes on as before.
 */
export function recordRanges(input: RecordRangesInput): string | undefined {
  return recordRangesDetailed(input)?.formula;
}

export function recordRangesDetailed(input: RecordRangesInput): RecordRanges | undefined {
  const { base, main, branch } = input;
  const formulas = { base, main, branch };
  const refs = {
    base: scanRefs(base.formula),
    main: scanRefs(main.formula),
    branch: scanRefs(branch.formula),
  };
  if (!refs.base.some(multiRow)) return undefined;
  if (refs.main.length !== refs.base.length || refs.branch.length !== refs.base.length)
    return undefined;
  for (const version of ['base', 'main', 'branch'] as const)
    if (refs[version].some((ref) => ref.sheet?.includes(':'))) return undefined;
  // the text around the references, merged three ways
  const shape = {
    base: skeleton(base.formula, refs.base),
    main: skeleton(main.formula, refs.main),
    branch: skeleton(branch.formula, refs.branch),
  };
  const edited: SideName[] = [];
  if (shape.main !== shape.base) edited.push('main');
  if (shape.branch !== shape.base) edited.push('branch');
  if (edited.length === 2 && shape.main !== shape.branch) return undefined;
  const textFrom: SideName = edited.length === 1 ? edited[0] : 'main';
  const placed: string[] = [];
  let ambiguous = false;
  const inDoubt: InDoubt[] = [];
  for (const [i, was] of refs.base.entries()) {
    const one = placeRef(input, i, was, refs.main[i], refs.branch[i], refs[textFrom][i], textFrom);
    if (one === undefined) return undefined;
    if (one.edited) for (const side of one.edited) if (!edited.includes(side)) edited.push(side);
    if (one.ambiguous) ambiguous = true;
    if (one.inDoubt) inDoubt.push(...one.inDoubt);
    placed.push(one.text);
  }
  const own = formulas[textFrom].formula;
  let out = '';
  let pos = 0;
  for (const [i, ref] of refs[textFrom].entries()) {
    out += own.slice(pos, ref.start) + placed[i];
    pos = ref.end;
  }
  return {
    formula: out + own.slice(pos),
    edited,
    ...(ambiguous ? { ambiguous: true as const, inDoubt } : {}),
  };
}

/** A version's reference in the merged file, and the transform that put it there. */
function intoMerged(
  input: RecordRangesInput,
  version: Version,
  ref: RefToken,
): { moved: RefToken | null; transform: SheetTransform } | undefined {
  const transform = lookupAnyCase(input.toMerged[version], ref.sheet ?? input[version].sheet);
  if (!transform) return undefined;
  if (transform.newName === null) return { moved: null, transform };
  return { moved: transformRef(ref, transform), transform };
}

/** A version's range's rows in the merged file, least and most; null when none survives. */
function mergedHull(
  input: RecordRangesInput,
  version: Version,
  ref: RefToken,
): readonly [number, number] | null {
  const into = lookupAnyCase(input.toMerged[version], ref.sheet ?? input[version].sheet);
  if (!into || into.newName === null) return null;
  const [lo, hi] = span(ref);
  if (hi - lo > MOST_ROWS) return null;
  return indexOf(into.rows).hull(lo, hi);
}

/**
 * One reference placed in the merged file, written with the sheet prefix of
 * the version whose text the formula takes (`shown`); undefined when it
 * cannot be placed for certain.
 */
function placeRef(
  input: RecordRangesInput,
  i: number,
  was: RefToken,
  mine: RefToken,
  theirs: RefToken,
  shown: RefToken,
  textFrom: SideName,
): { text: string; edited?: SideName[]; ambiguous?: boolean; inDoubt?: InDoubt[] } | undefined {
  const own = { main: mine, branch: theirs };
  const moved = {
    main: movedOnly(was, mine, input.base.sheet, input.fromBase.main),
    branch: movedOnly(was, theirs, input.base.sheet, input.fromBase.branch),
  };
  const reshaped = (['main', 'branch'] as const).filter((side) => !moved[side]);
  const write = (ref: RefToken | null, transform: SheetTransform): string =>
    ref && transform.newName !== null
      ? refText(ref, shown.sheet !== undefined ? transform.newName : undefined)
      : '#REF!';
  // a reference of one cell, row or column: the side that changed it, else Main's, moved
  if (!multiRow(was)) {
    const from = reshaped.length === 1 ? reshaped[0] : textFrom;
    const placedHere = intoMerged(input, from, own[from]);
    if (!placedHere) return { text: input[from].formula.slice(own[from].start, own[from].end) };
    const text = write(placedHere.moved, placedHere.transform);
    if (reshaped.length === 2) {
      const other = intoMerged(input, otherOf(from), own[otherOf(from)]);
      if (!other || write(other.moved, other.transform) !== text) return undefined;
    }
    return { text, edited: reshaped };
  }
  if (!reshaped.length) {
    // both moved it by their rows only: every record any version's range covers
    const placedHere = intoMerged(input, 'main', mine);
    if (!placedHere) return { text: input.main.formula.slice(mine.start, mine.end) };
    if (placedHere.transform.newName === null) return { text: '#REF!' };
    // Main's own ends may be records the other side moved (a sort): then its range is where the
    // records went, the hulls below; #REF! only when no record of any version's range survives
    const placed = placedHere.moved ?? columnsOnly(mine, placedHere.transform);
    if (!placed) return { text: '#REF!' };
    let least = placedHere.moved ? Math.min(placed.r1, placed.r2) : Infinity;
    let most = placedHere.moved ? Math.max(placed.r1, placed.r2) : -Infinity;
    for (const [version, ref] of [
      ['base', was],
      ['main', mine],
      ['branch', theirs],
    ] as const) {
      const hull = mergedHull(input, version, ref);
      if (!hull) continue;
      least = Math.min(least, hull[0]);
      most = Math.max(most, hull[1]);
    }
    if (!Number.isFinite(least)) return { text: '#REF!' };
    return { text: write({ ...placed, r1: least, r2: most }, placedHere.transform) };
  }
  // a side made the range longer or shorter: its records, with the other side's inserted next to them
  const results = reshaped.map((side) =>
    reshapedRange(input, i, side, own[side], own[otherOf(side)], was, moved[otherOf(side)]),
  );
  if (results.some((one) => one === undefined)) return undefined;
  const texts = results.map((one) => one && write(one.ref, one.transform));
  if (texts.length === 2 && texts[0] !== texts[1]) return undefined;
  return {
    text: must(texts[0], 'a reshaped range is placed'),
    edited: reshaped,
    ambiguous: results.some((one) => one?.ambiguous),
    inDoubt: results.flatMap((one) => one?.inDoubt ?? []),
  };
}

const otherOf = (side: SideName): SideName => (side === 'main' ? 'branch' : 'main');

/**
 * A range `side` made longer or shorter, in the merged file: the rows of its
 * own range, and each row the other side inserted strictly inside the
 * starting point's range next to a record the side's range keeps.
 */
function reshapedRange(
  input: RecordRangesInput,
  _i: number,
  side: SideName,
  ref: RefToken,
  otherRef: RefToken,
  was: RefToken,
  otherMovedOnly: boolean,
):
  | { ref: RefToken; transform: SheetTransform; ambiguous?: boolean; inDoubt: InDoubt[] }
  | undefined {
  const placedHere = intoMerged(input, side, ref);
  let ambiguous = false;
  const inDoubt: InDoubt[] = [];
  if (!placedHere || placedHere.transform.newName === null) return undefined;
  // the side's ends may be records the other side moved (a sort): its records' hull places it
  const placed = placedHere.moved ?? columnsOnly(ref, placedHere.transform);
  if (!placed) return undefined;
  const hull = mergedHull(input, side, ref);
  if (!hull) return undefined;
  let [least, most] = hull;
  // a range the side stretched over its own lines added past the end reads "through the last
  // record", so it reaches the other side's added past it too (formula.ts `AppendedRun`): the
  // end as the side's map places it, never short of the records' hull
  if (placedHere.moved) most = Math.max(most, span(placedHere.moved)[1]);
  const other = otherOf(side);
  const fromBaseSide = lookupAnyCase(input.fromBase[side], was.sheet ?? input.base.sheet);
  const fromBaseOther = lookupAnyCase(input.fromBase[other], was.sheet ?? input.base.sheet);
  const otherInto = lookupAnyCase(input.toMerged[other], otherRef.sheet ?? input[other].sheet);
  if (otherMovedOnly && fromBaseSide && fromBaseOther && otherInto?.newName) {
    const [baseLo, baseHi] = span(was);
    const [lo, hi] = span(ref);
    const [otherLo, otherHi] = span(otherRef);
    if (otherHi - otherLo <= MOST_ROWS) {
      const keeps = (baseRow: number | undefined): boolean => {
        if (baseRow === undefined || baseRow < baseLo || baseRow > baseHi) return false;
        const at = fromBaseSide.rows.record(baseRow);
        return at !== null && at >= lo && at <= hi;
      };
      const index = indexOf(fromBaseOther.rows);
      const originAt = (y: number) => (y >= 1 ? index.origin(y) : undefined);
      for (let y = otherLo; y <= otherHi; y++) {
        if (originAt(y) !== undefined) continue;
        // the records either side of the inserted row, as the other side has them
        let before: number | undefined;
        for (let k = y - 1; k >= otherLo - 1 && k >= 1 && before === undefined; k--)
          before = originAt(k);
        let after: number | undefined;
        for (let k = y + 1; k <= otherHi + 1 && after === undefined; k++) after = originAt(k);
        const strictlyInside =
          before !== undefined && after !== undefined && before >= baseLo && after <= baseHi;
        if (!strictlyInside || !(keeps(before) || keeps(after))) continue;
        // next to a record the range keeps and one it let go: at the end the side moved
        if (keeps(before) !== keeps(after)) {
          ambiguous = true;
          inDoubt.push({ side: other, sheet: otherRef.sheet ?? input[other].sheet, row: y });
        }
        const into = otherInto.rows.record(y);
        if (into === null) continue;
        least = Math.min(least, into);
        most = Math.max(most, into);
      }
    }
  }
  return {
    ref: { ...placed, r1: least, r2: most },
    transform: placedHere.transform,
    ambiguous,
    inDoubt,
  };
}

/**
 * A range with only its columns placed in the merged file (its rows to be
 * set from where its records went); null when none of its columns survives.
 */
function columnsOnly(ref: RefToken, transform: SheetTransform): RefToken | null {
  if (ref.kind === 'rows') return { ...ref };
  const first = transform.cols.rangeStart(ref.c1, ref.c2);
  const last = transform.cols.rangeEnd(ref.c1, ref.c2);
  return first === null || last === null ? null : { ...ref, c1: first, c2: last };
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
  /** a sheet's last row in this version (any case): a row past it is no record, though a pairing maps it */
  lastRow?: (sheet: string) => number | undefined;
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
  // the references in one order in all four: each range is read on its own, whatever else of
  // the formula's text a side edited (a wrapper, a constant)
  for (const name of ['merged', 'side', 'other'] as const)
    if (refs[name].length !== refs.base.length) return 'unrelated';
  // the text around the references is the three versions' merged three ways
  const text = {
    base: skeleton(base.formula, refs.base),
    side: skeleton(side.formula, refs.side),
    other: skeleton(other.formula, refs.other),
  };
  const mergedText =
    text.side === text.base ? text.other : text.other === text.base ? text.side : undefined;
  if (
    (mergedText === undefined && text.side !== text.other) ||
    skeleton(merged.formula, refs.merged) !== (mergedText ?? text.side)
  )
    return 'unrelated';
  let found: RecordsRead = 'unrelated';
  for (const i of refs.merged.keys()) {
    const one = rangeCovered(i, merged, versions, refs, budget);
    if (one === 'budget') return 'unrelated';
    // the worst reading of any range: missing, then extra, then covered
    if (READ_RANK[one] > READ_RANK[found]) found = one;
  }
  return found;
}

const READ_RANK: Record<RecordsRead, number> = { unrelated: 0, covered: 1, extra: 2, missing: 3 };

/** One reference of the merged formula read as records: as `recordsCovered`, or 'budget' when over it. */
function rangeCovered(
  i: number,
  merged: RangeVersion,
  versions: { base: CheckedVersion; side: CheckedVersion; other: CheckedVersion },
  refs: Record<'merged' | 'base' | 'side' | 'other', RefToken[]>,
  budget: { left: number },
): RecordsRead | 'budget' {
  const at = refs.merged[i];
  const placed = (name: 'base' | 'side' | 'other') => {
    const ref = refs[name][i];
    if (ref.sheet?.includes(':')) return undefined;
    const transform = lookupAnyCase(versions[name].toMerged, ref.sheet ?? versions[name].sheet);
    if (!transform?.newName) return undefined;
    if (transform.newName.toLowerCase() !== (at.sheet ?? merged.sheet).toLowerCase())
      return undefined;
    const index = indexOf(transform.rows);
    const end = versions[name].lastRow?.(ref.sheet ?? versions[name].sheet);
    // a row past the version's last is no record of it (a pairing maps the rows below the data)
    const pastEnd = (x: number) => {
      const from = index.origin(x);
      return end !== undefined && from !== undefined && from > end;
    };
    const origin = (x: number) => (pastEnd(x) ? undefined : index.origin(x));
    // a range's hull, of the rows that hold records: rows past the version's last hold none
    const hull = (lo: number, hi: number) =>
      index.hull(lo, end === undefined ? hi : Math.max(lo, Math.min(hi, end)));
    return { ref, transform, pastEnd, index: { hull, origin } };
  };
  const [was, mine, theirs] = [placed('base'), placed('side'), placed('other')];
  if (!was || !mine || !theirs || !multiRow(was.ref)) return 'unrelated';
  const movedMine = transformRef(mine.ref, mine.transform);
  const movedTheirs = transformRef(theirs.ref, theirs.transform);
  const same = (one: RefToken | null) =>
    !!one && one.c1 === at.c1 && one.c2 === at.c2 && one.kind === at.kind;
  if (!same(movedMine) && !same(movedTheirs)) return 'unrelated';
  const [lo, hi] = span(at);
  const ranges = { base: span(was.ref), side: span(mine.ref), other: span(theirs.ref) };
  let first = lo;
  let last = hi;
  let found: RecordsRead = 'covered';
  // a side's range stretched over its own lines added past the end reads through the last record
  // both sides added (formula.ts `AppendedRun`): its end as that side's map places it, past its hull
  let through = -Infinity;
  for (const [one, moved, range] of [
    [mine, movedMine, ranges.side],
    [theirs, movedTheirs, ranges.other],
  ] as const) {
    const hull = range[1] - range[0] > MOST_ROWS ? null : one.index.hull(range[0], range[1]);
    if (moved && hull && span(moved)[1] > hull[1]) through = Math.max(through, span(moved)[1]);
  }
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
  if (budget.left < 0) return 'budget';
  // what the merged range should hold, row by row of the merged file: a record of the starting
  // point as the side that changed whether its range holds it says (else as the starting point
  // had it); a row a side inserted, when that side's range holds it and, where the other side made
  // the range longer or shorter, it stands next to a record kept, inside the starting point's range
  const reshaped = { side: false, other: false };
  const rows: Array<{ x: number; fromBase?: number; want: boolean; inserted?: 'side' | 'other' }> =
    [];
  for (let x = first; x <= last; x++) {
    // below every version's data: no record, whatever the range does there
    if (was.pastEnd(x) && mine.pastEnd(x) && theirs.pastEnd(x)) {
      rows.push({ x, want: x >= lo && x <= hi });
      continue;
    }
    const fromBase = was.index.origin(x);
    const fromMine = mine.index.origin(x);
    const fromTheirs = theirs.index.origin(x);
    const inBase = inside(fromBase, ranges.base);
    const inMine = inside(fromMine, ranges.side);
    const inTheirs = inside(fromTheirs, ranges.other);
    if (fromBase !== undefined) {
      let want = inBase;
      if (fromMine !== undefined && inMine !== inBase) {
        reshaped.side = true;
        want = inMine;
      }
      if (fromTheirs !== undefined && inTheirs !== inBase) {
        reshaped.other = true;
        want = inTheirs;
      }
      rows.push({ x, fromBase, want });
    } else if (fromMine !== undefined && fromTheirs === undefined)
      rows.push({ x, want: inMine, inserted: 'side' });
    else if (fromTheirs !== undefined && fromMine === undefined)
      rows.push({ x, want: inTheirs, inserted: 'other' });
    else rows.push({ x, want: inMine || inTheirs });
  }
  if (reshaped.side && reshaped.other) return 'unrelated';
  for (const [k, row] of rows.entries()) {
    if (!row.want || !row.inserted) continue;
    const otherReshaped = row.inserted === 'side' ? reshaped.other : reshaped.side;
    if (!otherReshaped) continue;
    const before = rows.slice(0, k).findLast((one) => one.fromBase !== undefined);
    const after = rows.slice(k + 1).find((one) => one.fromBase !== undefined);
    const strictly =
      !!before &&
      !!after &&
      inside(before.fromBase, ranges.base) &&
      inside(after.fromBase, ranges.base);
    row.want = strictly && (!!before?.want || !!after?.want);
  }
  for (const row of rows) if (row.inserted && row.x <= through && row.x > lo) row.want = true;
  // the same read where the pairing has no run (the self-check's own): a side that stretched its
  // range over lines it added past the starting point's range, after its last record, reads through
  // the lines both added there; which of them the run takes in is the merge's rule (formula.ts)
  const lastRecord = rows.findLast(
    (row) => row.fromBase !== undefined && inside(row.fromBase, ranges.base),
  );
  if (lastRecord) {
    const tail = rows.filter((row) => row.x > lastRecord.x);
    const run = tail.slice(0, tail.findIndex((row) => row.fromBase !== undefined) >>> 0);
    const stretched = run.some(
      (row) =>
        (row.inserted === 'side' && inside(mine.index.origin(row.x), ranges.side)) ||
        (row.inserted === 'other' && inside(theirs.index.origin(row.x), ranges.other)),
    );
    if (stretched) for (const row of run) row.want = row.x >= lo && row.x <= hi;
  }
  for (const row of rows) {
    const inMerged = row.x >= lo && row.x <= hi;
    if (row.want && !inMerged) return 'missing';
    if (!row.want && inMerged && found === 'covered') found = 'extra';
  }
  if (found === 'missing' && (reshaped.side || reshaped.other)) found = 'covered';
  return found;
}

/** The position of the map's source that goes to x, or undefined when none does (x was inserted). */
export function originOf(map: AxisMap, x: number): number | undefined {
  return indexOf(map).origin(x);
}

/**
 * A range's rows moved by a transform as the records they cover (the
 * eighteenth review, must 3): the least and most row any of its records went
 * to, a record moved elsewhere (a sort) included, widened to where its two
 * ends go; null when none survives or the range is too long to read.
 */
export function recordRows(
  rows: AxisMap,
  r1: number,
  r2: number,
  ends: readonly [number, number] | null,
): [number, number] | null {
  const [lo, hi] = [Math.min(r1, r2), Math.max(r1, r2)];
  if (hi - lo > MOST_ROWS) return ends ? [ends[0], ends[1]] : null;
  const hull = indexOf(rows).hull(lo, hi);
  if (!hull) return ends ? [ends[0], ends[1]] : null;
  if (!ends) return [hull[0], hull[1]];
  return [Math.min(hull[0], ends[0]), Math.max(hull[1], ends[1])];
}

/**
 * A formula moved into another layout, each range of more than one row
 * covering the records it covered (`recordRows`); every other reference
 * moved as `transformFormula` moves it. For what stores a range on its own:
 * defined names, print areas, and the thresholds and formulas of rules.
 */
export function recordsFormula(formula: string, ownSheet: string, lookup: TransformLookup): string {
  return rewriteRefs(formula, (ref) => {
    const plain = (): string | null => movedRefText(ref, ownSheet, lookup);
    if (!multiRow(ref) || ref.sheet?.includes(':')) return plain();
    const transform = lookupAnyCase(lookup, ref.sheet ?? ownSheet);
    if (!transform?.newName) return plain();
    const moved = transformRef(ref, transform);
    // its ends may be records moved elsewhere (a sort): its columns placed, its rows where its records went
    const placed = moved ?? columnsOnly(ref, transform);
    if (!placed) return '#REF!';
    const rows = recordRows(transform.rows, ref.r1, ref.r2, moved ? span(moved) : null);
    if (!rows) return '#REF!';
    const out = { ...placed, r1: rows[0], r2: rows[1] };
    const [lo, hi] = span(ref);
    const unmoved =
      rows[0] === lo &&
      rows[1] === hi &&
      out.c1 === ref.c1 &&
      out.c2 === ref.c2 &&
      (ref.sheet === undefined || transform.newName === ref.sheet);
    if (unmoved) return null;
    return refText(out, ref.sheet !== undefined ? transform.newName : undefined);
  });
}
