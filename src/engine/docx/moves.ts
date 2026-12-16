/**
 * Paragraphs a side moved, as record identity (the seventeenth review, must
 * 2). The alignment reads a paragraph moved elsewhere as deleted where it
 * was and inserted where it went, so a side moving a clause the other side
 * deleted brought the clause back, silently, and one moving a clause the
 * other side edited was asked as a deletion, keeping it twice when kept.
 *
 * A move is a paragraph of the starting point the side deleted, and a
 * paragraph the side inserted somewhere else that is it: the same wording
 * (one of each, so a repeated line is no move), or most of the same words
 * (a move with an edit, for paragraphs long enough to tell). An insertion
 * next to where the paragraph was is a rewrite in place, not a move.
 */
import type { DocBlock, DocModel } from './parse';
import { normText } from './diff';

/** One side's paragraphs seen from the starting point (merge.ts `SideLayout`). */
export interface MoveLayout {
  indexOf: number[];
  insertedBefore: Map<number, number[]>;
}

export interface ParagraphMove {
  /** the paragraph of the starting point moved */
  base: number;
  /** the side's paragraph it became */
  index: number;
  /** the gap (starting-point index of the paragraph after it) where the side put it */
  gap: number;
  /** whether the side also reworded it */
  edited: boolean;
}

/** Shortest wording taken for a move by wording alone. */
const SHORTEST_EXACT = 12;
/** Shortest wording taken for a move with an edit. */
const SHORTEST_EDITED = 30;
/** Share of words a moved and edited paragraph keeps. */
const EDITED_OVERLAP = 0.6;
/** Most candidates compared word by word: past it, only moves by wording are found. */
const MOST_COMPARED = 40_000;

const keyOf = (block: DocBlock): string =>
  `${block.kind}|${block.style ?? ''}|${normText(block.text)}`;

function wordsOf(block: DocBlock): Set<string> {
  return new Set(
    normText(block.text)
      .toLowerCase()
      .match(/[\p{L}\p{N}]+/gu) ?? [],
  );
}

function overlap(a: Set<string>, b: Set<string>): number {
  if (!a.size || !b.size) return 0;
  let shared = 0;
  for (const word of a) if (b.has(word)) shared++;
  return shared / Math.max(a.size, b.size);
}

/** Items by a key, in order. */
function group<T>(items: T[], key: (item: T) => string): Map<string, T[]> {
  const out = new Map<string, T[]>();
  for (const item of items) {
    const k = key(item);
    const list = out.get(k);
    if (list) list.push(item);
    else out.set(k, [item]);
  }
  return out;
}

/** Whether a paragraph is long enough to be taken for a move with an edit. */
const long = (block: DocBlock): boolean => normText(block.text).length >= SHORTEST_EDITED;

/** Whether a gap is where paragraph `index` was: just before it or just after it. */
const atItsPlace = (gap: number, index: number): boolean => gap === index || gap === index + 1;

/** The paragraphs a side moved, each found once. */
export function paragraphMoves(
  base: DocModel,
  side: DocModel,
  layout: MoveLayout,
): ParagraphMove[] {
  const deleted: number[] = [];
  layout.indexOf.forEach((at, index) => {
    if (at < 0 && base.blocks[index]?.kind === 'p') deleted.push(index);
  });
  const inserted: Array<{ index: number; gap: number }> = [];
  for (const [gap, indices] of layout.insertedBefore)
    for (const index of indices)
      if (side.blocks[index]?.kind === 'p') inserted.push({ index, gap });
  if (!deleted.length || !inserted.length) return [];
  const moves: ParagraphMove[] = [];
  // by wording: one deleted and one inserted with it
  const deletedBy = group(deleted, (index) => keyOf(base.blocks[index]));
  const insertedBy = group(inserted, (one) => keyOf(side.blocks[one.index]));
  const taken = { base: new Set<number>(), side: new Set<number>() };
  for (const [key, was] of deletedBy) {
    const now = insertedBy.get(key);
    if (was.length !== 1 || now?.length !== 1) continue;
    const [index, one] = [was[0], now[0]];
    if (normText(base.blocks[index].text).length < SHORTEST_EXACT || atItsPlace(one.gap, index))
      continue;
    moves.push({ base: index, index: one.index, gap: one.gap, edited: false });
    taken.base.add(index);
    taken.side.add(one.index);
  }
  // with an edit: most of the same words, the one paragraph each is most like
  const was = deleted.filter((index) => !taken.base.has(index) && long(base.blocks[index]));
  const now = inserted.filter((one) => !taken.side.has(one.index) && long(side.blocks[one.index]));
  if (!was.length || !now.length || was.length * now.length > MOST_COMPARED) return moves;
  const wasWords = was.map((index) => wordsOf(base.blocks[index]));
  const best = now.map((one) => {
    const words = wordsOf(side.blocks[one.index]);
    let at = -1;
    let share = 0;
    let second = 0;
    wasWords.forEach((other, k) => {
      const s = overlap(words, other);
      if (s > share) [second, share, at] = [share, s, k];
      else if (s > second) second = s;
    });
    return { one, at, share, second };
  });
  const claimed = new Map<number, number>();
  for (const { at } of best) if (at >= 0) claimed.set(at, (claimed.get(at) ?? 0) + 1);
  for (const { one, at, share, second } of best) {
    if (at < 0 || share < EDITED_OVERLAP || share - second < 0.1 || claimed.get(at) !== 1) continue;
    const index = was[at];
    if (atItsPlace(one.gap, index)) continue;
    moves.push({ base: index, index: one.index, gap: one.gap, edited: true });
  }
  return moves;
}

type MoveSide = 'main' | 'branch';

/**
 * Two neighbouring paragraphs swapped read either way: "X moved below Y" is
 * "Y moved above X". The alignment picks one; where the other side moved Y
 * (and not X), the swap is read as Y moved, so a paragraph both sides moved,
 * to different places, is found as one paragraph and asked about (the
 * seventeenth review, W4: Main moved clause 2 to the top, read as clause 1
 * moving down, and the draft moved clause 2 to the end; no question was
 * asked). Returns each side's layout, a copy where it was read again.
 */
export function movesAlike<L extends MoveLayout>(
  base: DocModel,
  versions: Record<MoveSide, DocModel>,
  layouts: Record<MoveSide, L>,
): Record<MoveSide, L> {
  const moves = {
    main: paragraphMoves(base, versions.main, layouts.main),
    branch: paragraphMoves(base, versions.branch, layouts.branch),
  };
  const out = { ...layouts };
  for (const side of ['main', 'branch'] as const) {
    const other = side === 'main' ? 'branch' : 'main';
    const theirs = new Set(moves[other].map((move) => move.base));
    for (const move of moves[side]) {
      if (move.edited || theirs.has(move.base)) continue;
      const x = move.base;
      const down = move.gap === x + 2;
      if (!down && move.gap !== x - 1) continue;
      const y = down ? x + 1 : x - 1;
      if (!theirs.has(y)) continue;
      const layout = out[side];
      const iy = layout.indexOf[y];
      if (iy < 0 || keyOf(versions[side].blocks[iy]) !== keyOf(base.blocks[y])) continue;
      const read = again(layout, x, y, move.index, iy, down);
      if (read) out[side] = read;
    }
  }
  return out;
}

/** `layout` with paragraph `x` kept (as `ix`) and `y` moved past it (as `iy`); undefined when other insertions stand between them. */
function again<L extends MoveLayout>(
  layout: L,
  x: number,
  y: number,
  ix: number,
  iy: number,
  down: boolean,
): L | undefined {
  const insertedBefore = new Map([...layout.insertedBefore].map(([gap, list]) => [gap, [...list]]));
  const at = (gap: number) => insertedBefore.get(gap) ?? [];
  const set = (gap: number, list: number[]) => {
    if (list.length) insertedBefore.set(gap, list);
    else insertedBefore.delete(gap);
  };
  if (down) {
    // the side reads: ..., y, x — x's copy first after y, nothing between x's old place and y
    const after = at(x + 2);
    if (at(x + 1).length || after[0] !== ix) return undefined;
    set(x + 2, after.slice(1));
    set(x, [...at(x), iy]);
  } else {
    // the side reads: x, y, ... — x's copy last before y, nothing between y and x's old place
    const before = at(y);
    if (at(x).length || before.at(-1) !== ix) return undefined;
    set(y, before.slice(0, -1));
    set(x + 1, [iy, ...at(x + 1)]);
  }
  const indexOf = [...layout.indexOf];
  indexOf[x] = ix;
  indexOf[y] = -1;
  return { ...layout, indexOf, insertedBefore };
}
