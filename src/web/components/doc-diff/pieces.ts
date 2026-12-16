/**
 * A changed paragraph's word changes, cut into pieces that know where they sit in the text before
 * and after. Cut where the formatting changes, each piece can be drawn bold, italic or underlined
 * as its own words are; cut where a table's cells meet, each lands in its cell. The engine diffs a
 * table as one text, rows on lines and cells between " | " (docx/parse.ts); cells are found by
 * their lengths, never by looking for a bar, which a cell may hold itself.
 */
import type { DocBlock, Segment } from '../../../engine/browser';

type Run = NonNullable<DocBlock['runs']>[number];
type Look = Pick<Run, 'b' | 'i' | 'u'>;

/** Which side a drawing shows: both (a redline), or one side alone. */
export type Side = 'both' | 'before' | 'after';

export interface Piece extends Look {
  op: Segment['op'];
  text: string;
  /** where the piece starts in the text before and after (a deletion is before only, an insertion after only) */
  at: { before?: number; after?: number };
}

/** The word changes as pieces, each placed in the text it belongs to. */
export function piecesOf(segments: readonly Segment[]): Piece[] {
  let before = 0;
  let after = 0;
  return segments.map((segment) => {
    const at = {
      ...(segment.op === 'ins' ? {} : { before }),
      ...(segment.op === 'del' ? {} : { after }),
    };
    if (segment.op !== 'ins') before += segment.text.length;
    if (segment.op !== 'del') after += segment.text.length;
    return { op: segment.op, text: segment.text, at };
  });
}

/** Cuts every piece at the given places of the text before and after. */
function cutAt(pieces: readonly Piece[], cuts: { before: number[]; after: number[] }): Piece[] {
  const out: Piece[] = [];
  for (const piece of pieces) {
    const inside = new Set<number>();
    for (const side of ['before', 'after'] as const) {
      const start = piece.at[side];
      if (start === undefined) continue;
      for (const cut of cuts[side]) {
        if (cut > start && cut < start + piece.text.length) inside.add(cut - start);
      }
    }
    let from = 0;
    for (const to of [...[...inside].toSorted((a, b) => a - b), piece.text.length]) {
      out.push({
        ...piece,
        text: piece.text.slice(from, to),
        at: {
          ...(piece.at.before === undefined ? {} : { before: piece.at.before + from }),
          ...(piece.at.after === undefined ? {} : { after: piece.at.after + from }),
        },
      });
      from = to;
    }
  }
  return out;
}

/** The side whose text a piece is read in, for a drawing of `side`. */
const readIn = (piece: Piece, side: Side): 'before' | 'after' =>
  side === 'before' || piece.op === 'del' ? 'before' : 'after';

const ends = (lengths: readonly number[]): number[] => {
  let at = 0;
  return lengths.map((length) => (at += length));
};

/**
 * The pieces with the formatting of the words they are cut from, on the side each is read in.
 * Runs that do not add up to the text (the reader trusts them only for paragraphs) are not used.
 */
export function withRuns(
  pieces: readonly Piece[],
  beforeRuns: readonly Run[] | undefined,
  afterRuns: readonly Run[] | undefined,
  side: Side,
): Piece[] {
  const texts = { before: '', after: '' };
  for (const piece of pieces) {
    if (piece.op !== 'ins') texts.before += piece.text;
    if (piece.op !== 'del') texts.after += piece.text;
  }
  const runs = { before: beforeRuns ?? [], after: afterRuns ?? [] };
  const trusted = (which: 'before' | 'after'): boolean =>
    runs[which].length > 0 && runs[which].map((run) => run.text).join('') === texts[which];
  if (!trusted('before') && !trusted('after')) return [...pieces];
  const runEnds = {
    before: trusted('before') ? ends(runs.before.map((run) => run.text.length)) : [],
    after: trusted('after') ? ends(runs.after.map((run) => run.text.length)) : [],
  };
  return cutAt(pieces, runEnds).map((piece) => {
    const which = readIn(piece, side);
    const at = piece.at[which];
    if (at === undefined || !trusted(which)) return piece;
    const run = runs[which][runEnds[which].findIndex((end) => end > at)];
    if (!run) return piece;
    return {
      ...piece,
      ...(run.b ? { b: true } : {}),
      ...(run.i ? { i: true } : {}),
      ...(run.u ? { u: true } : {}),
    };
  });
}

/** Where each cell starts and ends in the table's text, rows on lines and cells between " | ". */
interface CellPlace {
  row: number;
  cell: number;
  start: number;
  end: number;
}

const ROW_BREAK = '\n'.length;
const CELL_BREAK = ' | '.length;

function cellPlaces(rows: readonly (readonly string[])[]): CellPlace[] {
  const places: CellPlace[] = [];
  let at = 0;
  rows.forEach((cells, row) => {
    if (row > 0) at += ROW_BREAK;
    cells.forEach((text, cell) => {
      if (cell > 0) at += CELL_BREAK;
      places.push({ row, cell, start: at, end: at + text.length });
      at += text.length;
    });
  });
  return places;
}

/** Whether two tables have the same rows and the same number of cells in each. */
export function sameShape(
  before: readonly (readonly string[])[],
  after: readonly (readonly string[])[],
): boolean {
  return before.length === after.length && before.every((row, r) => row.length === after[r].length);
}

/**
 * The pieces of a table, by row and cell, as one side draws it: `before` and `after` on that
 * side's own rows, `both` (a redline, for tables of the same shape) on the rows after, with each
 * deletion in the cell it was deleted from. What lies between cells (the bars and lines) is left out.
 */
export function tableCells(
  pieces: readonly Piece[],
  before: readonly (readonly string[])[],
  after: readonly (readonly string[])[],
  side: Side,
): Piece[][][] {
  const places = { before: cellPlaces(before), after: cellPlaces(after) };
  const cut = cutAt(pieces, {
    before: places.before.flatMap((p) => [p.start, p.end]),
    after: places.after.flatMap((p) => [p.start, p.end]),
  });
  const drawn = side === 'before' ? before : after;
  const cells: Piece[][][] = drawn.map((row) => row.map(() => []));
  for (const piece of cut) {
    if (side === 'before' && piece.op === 'ins') continue;
    if (side === 'after' && piece.op === 'del') continue;
    const which = readIn(piece, side);
    const at = piece.at[which];
    // in a cell when it starts inside one; an empty piece or one between cells is not drawn
    const place = places[which].find((p) => at !== undefined && at >= p.start && at < p.end);
    if (!place || !piece.text) continue;
    cells[place.row]?.[place.cell]?.push(piece);
  }
  return cells;
}
