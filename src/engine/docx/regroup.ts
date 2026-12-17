/**
 * Paragraphs a side joined or split (the eighteenth review, should 7). The
 * alignment reads two clauses joined into one as one clause edited and the
 * other deleted, so where the other side deleted one of the two, the join
 * came in unasked with the deleted clause's words inside it, or "delete"
 * removed the clause kept as well. A join (two paragraphs of the starting
 * point become one) and a split (one becomes two) are read as such here: the
 * paragraphs of the starting point and the side's that hold the same words,
 * which the merge takes as one block (merge.ts).
 */
import { normText } from './diff';
import type { DocBlock, DocModel } from './parse';
import type { MoveLayout } from './moves';

export interface Regroup {
  /** the starting point's paragraphs [from, to) */
  from: number;
  to: number;
  /** the side's paragraphs that hold their words, in order */
  indices: number[];
  /** two of the starting point's became one (a join), or one became two (a split) */
  kind: 'join' | 'split';
}

/** Share of each part's words a join or split with an edit keeps. */
const KEPT_SHARE = 0.8;
/** Fewest words of each part for a join or split with an edit. */
const FEWEST_WORDS = 3;

const wordsOf = (text: string): Set<string> =>
  new Set(
    normText(text)
      .toLowerCase()
      .match(/[\p{L}\p{N}]+/gu) ?? [],
  );

/** How much of `words` is in `of` (0 to 1). */
function shareIn(words: Set<string>, of: Set<string>): number {
  if (!words.size) return 0;
  let found = 0;
  for (const word of words) if (of.has(word)) found++;
  return found / words.size;
}

const squeezed = (text: string): string => text.replace(/\s+/g, '');

/**
 * Whether `whole` holds the words of `parts`, in order: their text end to end
 * (spaces aside), or with an edit, most of each part's words in it and most
 * of its words theirs. Every part has words of its own: a paragraph joined
 * with an empty one is the empty one deleted.
 */
function holds(parts: string[], whole: string): boolean {
  if (parts.some((part) => !/[\p{L}\p{N}]/u.test(part))) return false;
  // a part as it was is the other one deleted, or a paragraph added
  if (parts.some((part) => squeezed(part) === squeezed(whole))) return false;
  if (squeezed(whole) === parts.map(squeezed).join('')) return true;
  const partWords = parts.map(wordsOf);
  if (partWords.some((words) => words.size < FEWEST_WORDS)) return false;
  const wholeWords = wordsOf(whole);
  const all = new Set(partWords.flatMap((words) => [...words]));
  return (
    partWords.every((words) => shareIn(words, wholeWords) >= KEPT_SHARE) &&
    shareIn(wholeWords, all) >= KEPT_SHARE
  );
}

const paragraphs = (model: DocModel, indices: number[]): DocBlock[] | undefined => {
  const blocks = indices.map((index) => model.blocks[index]);
  return blocks.every((block) => block?.kind === 'p') ? blocks : undefined;
};

/** Whether side indices follow one another. */
const consecutive = (indices: number[]): boolean =>
  indices.every((index, k) => k === 0 || index === indices[k - 1] + 1);

/** The side's paragraphs that may be the join of `k` and `k + 1`. */
function joinCandidates(layout: MoveLayout, k: number): number[][] {
  const [a, b] = [layout.indexOf[k], layout.indexOf[k + 1]];
  const inside = layout.insertedBefore.get(k + 1) ?? [];
  if (a >= 0 && b >= 0) return [];
  if (a >= 0 || b >= 0) return inside.length ? [] : [[a >= 0 ? a : b]];
  if (inside.length) return inside.length === 1 ? [inside] : [];
  const before = layout.insertedBefore.get(k)?.at(-1);
  const after = layout.insertedBefore.get(k + 2)?.[0];
  return [before, after].filter((index) => index !== undefined).map((index) => [index]);
}

/** The side's pairs of paragraphs that may be paragraph `k` split. */
function splitCandidates(layout: MoveLayout, k: number): number[][] {
  const a = layout.indexOf[k];
  const before = layout.insertedBefore.get(k) ?? [];
  const after = layout.insertedBefore.get(k + 1) ?? [];
  const out: number[][] =
    a >= 0
      ? [
          [before.at(-1) ?? -1, a],
          [a, after[0] ?? -1],
        ]
      : [before.slice(-2), after.slice(0, 2), [before.at(-1) ?? -1, after[0] ?? -1]];
  return out.filter((pair) => pair.length === 2 && pair.every((index) => index >= 0));
}

/** The paragraphs a side joined or split, none overlapping another. */
export function regroups(base: DocModel, side: DocModel, layout: MoveLayout): Regroup[] {
  const out: Regroup[] = [];
  const length = layout.indexOf.length;
  for (let k = 0; k < length; k++) {
    const pair = paragraphs(base, [k, k + 1]);
    const join =
      k + 1 < length && pair
        ? joinCandidates(layout, k).find((indices) => {
            const whole = paragraphs(side, indices);
            return (
              whole &&
              holds(
                pair.map((block) => block.text),
                whole[0].text,
              )
            );
          })
        : undefined;
    if (join) {
      out.push({ from: k, to: k + 2, indices: join, kind: 'join' });
      k++;
      continue;
    }
    const one = paragraphs(base, [k]);
    const split = one
      ? splitCandidates(layout, k).find((indices) => {
          const parts = paragraphs(side, indices);
          return (
            parts &&
            consecutive(indices) &&
            holds(
              parts.map((block) => block.text),
              one[0].text,
            )
          );
        })
      : undefined;
    if (split) out.push({ from: k, to: k + 1, indices: split, kind: 'split' });
  }
  return out;
}
