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
}

/** What the readings need to know of the two sheets' rows. */
export interface RowLook {
  /** the paired columns (their positions) where old row `a` and new row `b` (0-based) differ */
  differing(a: number, b: number): number[];
  /** per paired column of names: each row's name (0-based row -> name), only names no other row holds */
  names: Array<{ a: Map<number, number>; b: Map<number, number> }>;
}

/** The disputed stretches and swaps of one side's row pairing. */
export function rowDisputes(pairs: AlignPair[], look: RowLook): RowDispute[] {
  return [...shiftDisputes(pairs, look), ...nameDisputes(pairs, look)];
}

/**
 * Stretches where the side deleted as many rows as it added, with rows paired
 * between them: read row by row in place instead, about as cheap.
 */
function shiftDisputes(pairs: AlignPair[], look: RowLook): RowDispute[] {
  const out: RowDispute[] = [];
  let offset = 0;
  let start = -1;
  let startOffset = 0;
  for (let t = 0; t < pairs.length; t++) {
    const { a, b } = pairs[t];
    const before = offset;
    if (a !== null && b === null) offset++;
    if (a === null && b !== null) offset--;
    if (start < 0 && offset !== before) {
      start = t;
      startOffset = before;
    }
    if (start >= 0 && offset === startOffset) {
      const dispute = shiftDispute(pairs, start, t, look);
      if (dispute) out.push(dispute);
      start = -1;
    }
  }
  return out;
}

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
  if (inPlace > chosen * SHIFT_MARGIN + SHIFT_SLACK) return null;
  const changedColumns = new Set(inPlaceChanges.flat());
  // read in place, only one column may change (new values typed down it): where more do, whole
  // records moved (an id and its amount), and deleting one and adding another is the reading
  if (changedColumns.size > 1) return null;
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

/**
 * Two rows paired in place whose names swapped (each now holds the name the
 * other held, and no other row holds either): read as the records moved with
 * their names instead.
 */
function nameDisputes(pairs: AlignPair[], look: RowLook): RowDispute[] {
  const out: RowDispute[] = [];
  const seen = new Set<string>();
  const partnerOf = new Map<number, number>();
  for (const { a, b } of pairs) if (a !== null && b !== null) partnerOf.set(a, b);
  for (const names of look.names) {
    if (names.a.size < MIN_NAMES || names.b.size < MIN_NAMES) continue;
    const rowOfName = new Map<number, number>();
    for (const [row, name] of names.a) rowOfName.set(name, row);
    for (const [a, b] of partnerOf) {
      const [nameA, nameB] = [names.a.get(a), names.b.get(b)];
      if (nameA === undefined || nameB === undefined || nameA === nameB) continue;
      const other = rowOfName.get(nameB);
      if (other === undefined || other === a) continue;
      const otherB = partnerOf.get(other);
      // a swap: the other row now holds this row's name
      if (otherB === undefined || names.b.get(otherB) !== nameA) continue;
      const [first, last] = a < other ? [a, other] : [other, a];
      const key = `${first}:${last}`;
      if (seen.has(key)) continue;
      seen.add(key);
      out.push({
        reading: 'names',
        rows: [first + 1, last + 1],
        other: movedWithNames(pairs, first, last),
        span: [first + 1, last + 1],
        deleted: [first + 1, last + 1],
        added: [],
      });
    }
  }
  return out;
}

/**
 * The pairing that follows the two records' names, keeping one of them
 * (`keep`, 0-based: the record the other side edited) paired with the row its
 * name moved to. Pairings keep their order, so the other record, and any
 * rows between the two, are deleted where they were and added where they now
 * stand, as a sort's rows are.
 */
export function movedWithNames(
  pairs: AlignPair[],
  first: number,
  last: number,
  keep: number = first,
): AlignPair[] {
  const at = (row: number) => pairs.findIndex((pair) => pair.a === row);
  const [from, to] = [at(first), at(last)];
  const [bFirst, bLast] = [pairs[from].b, pairs[to].b];
  if (bFirst === null || bLast === null) return pairs;
  const between = pairs.slice(from + 1, to);
  const deleted = between.flatMap((pair): AlignPair[] =>
    pair.a === null ? [] : [{ a: pair.a, b: null, kind: 'deleted' }],
  );
  const added = between.flatMap((pair): AlignPair[] =>
    pair.b === null ? [] : [{ a: null, b: pair.b, kind: 'inserted' }],
  );
  const region: AlignPair[] =
    keep === last
      ? // the later record stands where the earlier's name was: kept there; the rest go and come back below
        [
          { a: first, b: null, kind: 'deleted' },
          ...deleted,
          { a: last, b: bFirst, kind: 'similar' },
          ...added,
          { a: null, b: bLast, kind: 'inserted' },
        ]
      : // the earlier record stands where the later's name was: the rest come in above it and go below
        [
          { a: null, b: bFirst, kind: 'inserted' },
          ...added,
          { a: first, b: bLast, kind: 'similar' },
          ...deleted,
          { a: last, b: null, kind: 'deleted' },
        ];
  return [...pairs.slice(0, from), ...region, ...pairs.slice(to + 1)];
}
