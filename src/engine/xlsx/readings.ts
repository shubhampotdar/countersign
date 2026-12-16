/**
 * Two readings of one side's rows (the fourteenth review's follow-up): where
 * the pairing chosen for a side and another pairing explain its change about
 * equally, the rows whose record differs between them are disputed. The merge
 * asks which reading was meant when the other side edited one of those rows,
 * instead of choosing silently.
 *
 * - shift: a stretch where the side deleted as many rows as it added (inputs
 *   pasted one row up: the top row deleted, one added at the end), read
 *   against the same rows typed over in place;
 * - names: rows paired in place whose names moved between them (two names
 *   swapped), read against the records moved with their names.
 */
import type { AlignPair } from '../common/align';

/**
 * The other pairing explains a change about as well as the chosen one when it
 * takes at most this many times the chosen one's edits, plus `SHIFT_SLACK`.
 * Edits are counted as a person makes them: each row deleted or added is one,
 * and so is each run of cells changed down one column (new values pasted
 * over a column's block, however long). Pasting inputs up a row is one block
 * typed over, or a row deleted and one added: 1 against 2.
 */
const SHIFT_MARGIN = 1.25;
const SHIFT_SLACK = 1;

/** Fewest rows holding a different name a column needs to be read as names. */
const MIN_NAMES = 3;

export interface RowDispute {
  reading: 'shift' | 'names';
  /** the starting point's rows (1-based) whose record differs between the readings */
  rows: number[];
  /** the whole row pairing under the other reading */
  other: AlignPair[];
  /** the starting point's rows (1-based, first and last) the dispute spans */
  span: [number, number];
  /** shift: the starting point's rows the side deleted (1-based); names: the rows whose names moved */
  deleted: number[];
  /** shift: the side's rows it added (1-based, on that side) */
  added: number[];
  /** names: each moved record's row at the starting point and the row whose place it took (1-based) */
  moves?: Array<[number, number]>;
}

/** What the readings need to know of the two sheets' rows. */
export interface RowLook {
  /** the paired columns (their positions) where old row `a` and new row `b` (0-based) differ */
  differing(a: number, b: number): number[];
  /**
   * Whether new row `b` could be old row `a` with new values typed over it
   * (0-based): the same cells filled, each formula of the same shape, each
   * constant of the same kind, only the constants' values changed.
   */
  retyped(a: number, b: number): boolean;
  /** per paired column of names: each row's name (0-based row -> name), only names no other row holds */
  names: Array<{ a: Map<number, number>; b: Map<number, number> }>;
}

/** The disputed stretches and swaps of one side's row pairing. */
export function rowDisputes(pairs: AlignPair[], look: RowLook): RowDispute[] {
  return [...shiftDisputes(pairs, look), ...nameDisputes(pairs, look)];
}

/**
 * Stretches where the side deleted as many rows as it added, with rows paired
 * between them: read row by row in place instead, about as cheap. A stretch
 * starts at any row deleted or added, whatever the rows deleted or added
 * around it (a title row inserted above a block whose inputs moved up a row,
 * the fifteenth review's g02 B), and ends where as many rows were added as
 * deleted since; the first such stretch from a row that reads two ways is
 * taken, and the next tried from past it.
 */
function shiftDisputes(pairs: AlignPair[], look: RowLook): RowDispute[] {
  const out: RowDispute[] = [];
  const events: number[] = [];
  // balance[t + 1]: rows deleted less rows added up to pair t; a stretch from s ends at the
  // first t >= s where it comes back to balance[s], found for every s in one pass from the end
  // (a scan from each start was quadratic where half a million rows were added)
  const balance = [0];
  for (let t = 0; t < pairs.length; t++) {
    const { a, b } = pairs[t];
    if ((a === null) !== (b === null)) events.push(t);
    balance.push(
      balance[t] + (a !== null && b === null ? 1 : 0) - (a === null && b !== null ? 1 : 0),
    );
  }
  const endFrom: number[] = Array.from({ length: pairs.length }, () => -1);
  const nextAt = new Map<number, number>();
  for (let t = pairs.length - 1; t >= 0; t--) {
    nextAt.set(balance[t + 1], t);
    endFrom[t] = nextAt.get(balance[t]) ?? -1;
  }
  // from each row deleted or added; past MAX_STARTS of them, from where the last stretch ended only
  const every = events.length <= MAX_STARTS;
  let done = -1;
  for (const start of events) {
    if (start <= done) continue;
    const end = endFrom[start];
    if (end < 0) continue;
    const dispute = shiftDispute(pairs, start, end, look);
    if (dispute) {
      out.push(dispute);
      done = end;
    } else if (!every) done = end;
  }
  return out;
}

/** Rows deleted or added past which a stretch is tried only from where the last one ended. */
const MAX_STARTS = 64;

function shiftDispute(
  pairs: AlignPair[],
  from: number,
  to: number,
  look: RowLook,
): RowDispute | null {
  const stretch = pairs.slice(from, to + 1);
  // a row replaced in place (deleted and another put there, nothing paired between) is its own conflict
  if (!stretch.some((pair) => pair.a !== null && pair.b !== null)) return null;
  const oldRows = stretch.flatMap((pair) => (pair.a === null ? [] : [pair.a]));
  const newRows = stretch.flatMap((pair) => (pair.b === null ? [] : [pair.b]));
  const chosen = editsOf(
    stretch.map(({ a, b }) => (a !== null && b !== null ? look.differing(a, b) : null)),
  );
  const inPlaceChanges = oldRows.map((a, i) => look.differing(a, newRows[i]));
  const inPlace = editsOf(inPlaceChanges);
  // how close the readings are decides, not how many columns changed (the fifteenth review);
  // read in place, each row must be its old row with values typed over (a header is not a title)
  if (inPlace > chosen * SHIFT_MARGIN + SHIFT_SLACK) return null;
  if (!oldRows.every((a, i) => look.retyped(a, newRows[i]))) return null;
  if (recordsMovedWhole(stretch, newRows, inPlaceChanges, look)) return null;
  // read in place, a row holding another row's name is a record moved (a sort), not values typed over
  if (namesMoveInPlace(oldRows, newRows, look)) return null;
  const partner = new Map<number, number | null>();
  for (const { a, b } of stretch) if (a !== null) partner.set(a, b);
  const rows = oldRows.filter((a, i) => partner.get(a) !== newRows[i]).map((a) => a + 1);
  return {
    reading: 'shift',
    rows,
    other: [
      ...pairs.slice(0, from),
      ...oldRows.map((a, i): AlignPair => ({ a, b: newRows[i], kind: 'similar' })),
      ...pairs.slice(to + 1),
    ],
    span: [oldRows[0] + 1, oldRows[oldRows.length - 1] + 1],
    deleted: stretch.flatMap((pair) => (pair.a !== null && pair.b === null ? [pair.a + 1] : [])),
    added: stretch.flatMap((pair) => (pair.a === null && pair.b !== null ? [pair.b + 1] : [])),
  };
}

/**
 * Whether read in place the stretch has two or more columns typed over, on
 * rows the chosen pairing also pairs, that it leaves untouched on every row it
 * pairs (a value typed on a row only one reading adds is not moved): an id and its
 * amount both moved by a row is records moved whole (the in-place reading
 * needs two pastes that happen to agree), so the chosen reading is clearly
 * the better one. One column moved (inputs pasted up a row) reads both ways.
 */
function recordsMovedWhole(
  stretch: AlignPair[],
  newRows: number[],
  inPlaceChanges: number[][],
  look: RowLook,
): boolean {
  const paired = new Set(stretch.flatMap(({ a, b }) => (a !== null && b !== null ? [b] : [])));
  const typed = new Set(
    inPlaceChanges.flatMap((changed, i) => (paired.has(newRows[i]) ? changed : [])),
  );
  if (typed.size < 2) return false;
  return stretch.every(
    ({ a, b }) => a === null || b === null || look.differing(a, b).every((c) => !typed.has(c)),
  );
}

/**
 * The edits a pairing of consecutive rows takes: each row deleted or added
 * (`null`) is one, each run of rows changed in one column is one.
 */
function editsOf(changes: Array<number[] | null>): number {
  let edits = 0;
  let before = new Set<number>();
  for (const changed of changes) {
    if (changed === null) {
      edits++;
      before = new Set();
      continue;
    }
    for (const column of changed) if (!before.has(column)) edits++;
    before = new Set(changed);
  }
  return edits;
}

/** Whether pairing these rows in place gives one a name another of the old rows held. */
function namesMoveInPlace(oldRows: number[], newRows: number[], look: RowLook): boolean {
  for (const names of look.names) {
    if (names.a.size < MIN_NAMES || names.b.size < MIN_NAMES) continue;
    const rowOfName = new Map<number, number>();
    for (const [row, name] of names.a) rowOfName.set(name, row);
    for (let i = 0; i < oldRows.length; i++) {
      const name = names.b.get(newRows[i]);
      const held = name === undefined ? undefined : rowOfName.get(name);
      if (held !== undefined && held !== oldRows[i]) return true;
    }
  }
  return false;
}

/** Most rows one moving round of names may take (a rotation longer than this is read as typed). */
const MAX_ROUND = 12;

/**
 * Rows paired in place whose names moved round among them (two swapped, or
 * three or more rotated: each row now holds a name another of them held, and
 * no other row holds any of them): read as the records moved with their
 * names instead.
 */
function nameDisputes(pairs: AlignPair[], look: RowLook): RowDispute[] {
  const out: RowDispute[] = [];
  const seen = new Set<number>();
  const partnerOf = new Map<number, number>();
  for (const { a, b } of pairs) if (a !== null && b !== null) partnerOf.set(a, b);
  for (const names of look.names) {
    if (names.a.size < MIN_NAMES || names.b.size < MIN_NAMES) continue;
    const rowOfName = new Map<number, number>();
    for (const [row, name] of names.a) rowOfName.set(name, row);
    // the old row whose name the side's row paired with `row` now holds
    const nameFrom = (row: number): number | undefined => {
      const b = partnerOf.get(row);
      const name = b === undefined ? undefined : names.b.get(b);
      return name === undefined ? undefined : rowOfName.get(name);
    };
    for (const start of partnerOf.keys()) {
      if (seen.has(start)) continue;
      const from = nameFrom(start);
      if (from === undefined || from === start) continue;
      // follow the names round until they come back to the first row
      const round = [start];
      let at = from;
      while (at !== start && round.length <= MAX_ROUND) {
        if (round.includes(at)) break;
        round.push(at);
        const next = nameFrom(at);
        if (next === undefined) break;
        at = next;
      }
      if (at !== start || round.length > MAX_ROUND) continue;
      for (const row of round) seen.add(row);
      // each record now stands on the row of the one whose name it took: its name's new row
      const moves = round.map((row, i): [number, number] => [
        round[(i + 1) % round.length] + 1,
        row + 1,
      ]);
      const rows = round.map((row) => row + 1).toSorted((x, y) => x - y);
      const [first, last] = [rows[0], rows[rows.length - 1]];
      out.push({
        reading: 'names',
        rows,
        other: round.length === 2 ? movedWithNames(pairs, first - 1, last - 1) : pairs,
        span: [first, last],
        deleted: rows,
        added: [],
        moves,
      });
    }
  }
  return out.toSorted((x, y) => x.span[0] - y.span[0]);
}

/**
 * The pairing with one old row (`keepA`, 0-based) paired with the new row
 * its record moved to (`keepB`): a record moved with its name. Pairings keep
 * their order, so every pair that would cross it is broken, its old row
 * deleted where it was and its new row added where it now stands, as a
 * sort's rows are.
 */
export function pairedWith(pairs: AlignPair[], keepA: number, keepB: number): AlignPair[] {
  const before: AlignPair[] = [];
  const after: AlignPair[] = [];
  for (const pair of pairs) {
    const { a, b } = pair;
    if (a === keepA || b === keepB) {
      // the kept record's old pairing, and whatever held its new row: one side of each stays
      if (a !== null && a !== keepA)
        (a < keepA ? before : after).push({ a, b: null, kind: 'deleted' });
      if (b !== null && b !== keepB)
        (b < keepB ? before : after).push({ a: null, b, kind: 'inserted' });
      continue;
    }
    const low = (a === null || a < keepA) && (b === null || b < keepB);
    const high = (a === null || a > keepA) && (b === null || b > keepB);
    if (low) before.push(pair);
    else if (high) after.push(pair);
    else {
      // a pair that crosses the kept one: deleted on one side of it, added on the other
      if (a !== null) (a < keepA ? before : after).push({ a, b: null, kind: 'deleted' });
      if (b !== null) (b < keepB ? before : after).push({ a: null, b, kind: 'inserted' });
    }
  }
  return [...before, { a: keepA, b: keepB, kind: 'similar' }, ...after];
}

/** The pairing that follows two swapped records' names, keeping one (`keep`, 0-based) with its record's new row. */
export function movedWithNames(
  pairs: AlignPair[],
  first: number,
  last: number,
  keep: number = first,
): AlignPair[] {
  const partner = (row: number) => pairs.find((pair) => pair.a === row)?.b ?? null;
  const target = partner(keep === first ? last : first);
  return target === null ? pairs : pairedWith(pairs, keep, target);
}
