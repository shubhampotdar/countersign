/**
 * Document diff: align paragraphs (exact text first, then by word similarity),
 * then a word-level diff inside paragraphs that changed. Output is what a
 * redline view needs: per block, equal/inserted/deleted word segments.
 *
 * Three steps could cost the square of what a document holds: pairing
 * paragraphs in the gaps between identical ones, finding moved paragraphs
 * among the deleted and inserted ones, and diffing the words of a changed
 * paragraph. Each draws on the comparison's work budget (`DocWork`); past it
 * the result is coarser, and `DocDiff.notices` says how.
 */
import { diffArrays } from 'diff';
import { AlignBudget, alignSequences, sortedBagSimilarity, type AlignPair } from '../common/align';
import { must } from '../common/must';
import { plural } from '../common/text';
import type { DocBlock, DocModel } from './parse';
import { docResidueDifferences } from './residue';
import type { DocumentItemChanges } from '../items';
import { diffDocItems, summarizeDocItems } from './items';
import { paragraphMoves, type MoveLayout } from './moves';
import { normText } from './norm-text';

export interface Segment {
  op: 'eq' | 'ins' | 'del';
  text: string;
}

export interface BlockDiff {
  status: 'same' | 'modified' | 'inserted' | 'deleted';
  oldIndex: number | null;
  newIndex: number | null;
  /** word-level segments for modified blocks; whole text for inserted/deleted */
  segments: Segment[];
  styleChanged?: boolean;
  /**
   * the paragraph's formatting changed beyond its style (bold, alignment,
   * numbering, spacing …: DocBlock.shape), with or without its wording; a
   * paragraph only reformatted is modified, its segments all unchanged
   */
  formatChanged?: true;
  /** nearest heading above (for "Section 4 · Rent" style labels) */
  section?: string;
  /**
   * The paragraph moved: an inserted block and a deleted block that hold the
   * same (or nearly the same) paragraph. `to` / `from` is the index of the
   * other half in `blocks`; `edited` when the wording changed too, in which
   * case the inserted half's `segments` are the word changes against the old
   * wording. Statuses stay inserted/deleted, so merging and Word redlines
   * treat it as a deletion plus an insertion, as Word does without move tracking.
   */
  move?: { to?: number; from?: number; edited: boolean };
}

const NO_CHANGES = 'No changes';

export interface DocDiff extends Partial<DocumentItemChanges> {
  blocks: BlockDiff[];
  counts: {
    modified: number;
    inserted: number;
    deleted: number;
    moved: number;
    wordsAdded: number;
    wordsRemoved: number;
    /** header, footer and note items, one each; always set by the engine (optional only so counts built by hand still type) */
    items?: number;
    /** phrases of alsoDifferent, one each; always set by the engine */
    alsoDifferent?: number;
    /**
     * The number of entries the comparison lists, the one count of changes
     * (review 9, item 12; the server takes it rather than adding up the others):
     * 0 exactly when the comparison lists nothing and its summary is "No changes".
     * Always set by the engine; optional only so that diffs built by hand still type.
     *
     * Counted: every paragraph or table modified, added or removed, one each; a move
     * once; every header, footer and note item, one each; every phrase of
     * alsoDifferent, one each
     */
    changes?: number;
  };
  summary: string;
  /**
   * What the later version holds otherwise than the earlier and no block or
   * list above says, one phrase each (the tracked changes it arrived with);
   * absent when there is nothing (review 9, item 12)
   */
  alsoDifferent?: string[];
  /**
   * What the diff simplified because the work it would take was over budget,
   * one plain sentence each; absent when nothing was.
   */
  notices?: string[];
}

type DocCounts = DocDiff['counts'];

/**
 * Minimum word similarity for pairing two paragraphs in a gap between exact
 * matches (unequal and equal gap sizes). An equal-size gap is most often the
 * same paragraphs reworded, so the bar is low there.
 */
const PARAGRAPH_THRESHOLD = 0.45;
const PARAGRAPH_EQUAL_GAP_THRESHOLD = 0.2;

/** Paragraphs shorter than this (headings, "None.") recur too often to call one a move. */
const MOVE_MIN_WORDS = 8;

/** A deleted and an inserted paragraph at least this alike are one paragraph moved. */
const MOVE_SIMILARITY = 0.6;

/** A section label is the heading's first characters. */
const SECTION_LABEL_LENGTH = 60;

/**
 * Work one comparison may spend looking for moved paragraphs that were also
 * reworded: one unit per word compared or per paragraph looked up. About
 * 0.5 s on an Apple M3 Pro; see `benchmarks/engine/cases/diffs.ts`
 * (diffDocs-moves). Moves of unchanged paragraphs are found without it.
 */
export const MOVE_BUDGET = 150_000_000;

/**
 * Word comparisons one comparison may spend diffing the words of changed
 * paragraphs (between the words they start and end with alike). About 1 s
 * on an Apple M3 Pro; see `benchmarks/engine/cases/diffs.ts` (diffDocs-words).
 */
export const WORD_DIFF_BUDGET = 15_000_000;

/**
 * Largest number of word changes followed in one paragraph. The search keeps
 * a path per change made, so this bounds its memory as well as its time.
 */
const MAX_WORD_EDITS = 4_000;

/**
 * Word changes (inserted or deleted stretches) one comparison may show. Each
 * is an object here and several XML elements in a redline, so this bounds
 * the memory of the result: past it, a paragraph is one replaced passage.
 */
export const MAX_WORD_CHANGES = 1_000_000;

/**
 * The work one comparison of documents (a diff, a merge, a redline) may still
 * spend, and what it had to simplify. Shared by every step of the comparison,
 * so a document of many paragraphs cannot multiply it.
 */
export class DocWork {
  /** for aligning paragraphs */
  readonly align = new AlignBudget();
  /** for finding moved and reworded paragraphs */
  moves = MOVE_BUDGET;
  /** for diffing words */
  words = WORD_DIFF_BUDGET;
  /** word changes still to show */
  changes = MAX_WORD_CHANGES;
  /** some deleted and inserted paragraphs were not compared for moves */
  movesCut = false;
  /** changed paragraphs shown as one replaced passage rather than word by word */
  replacedWhole = 0;

  /** One sentence for each simplification made, for a reader of the result: a comparison's, or a merge's. */
  notices(of: 'comparison' | 'merge' = 'comparison'): string[] {
    const notices: string[] = [];
    if (this.align.coarseGaps)
      notices.push(
        of === 'merge'
          ? 'Some paragraphs were lined up by position rather than by wording, because comparing them all would take too long, so the merge may have paired paragraphs that do not belong together. Check the merged document.'
          : 'Some paragraphs were matched by position rather than by wording, because comparing them all would take too long, so a change listed there may compare two paragraphs that do not belong together.',
      );
    if (this.movesCut)
      notices.push(
        'Not every deleted paragraph was compared with every inserted one to find moved paragraphs, because there were too many to compare, so a moved paragraph may be shown as deleted in one place and inserted in another.',
      );
    if (this.replacedWhole)
      notices.push(
        `${plural(this.replacedWhole, 'changed paragraph')} ${this.replacedWhole === 1 ? 'is' : 'are'} shown as one replaced passage rather than word by word, because comparing their words would take too long.`,
      );
    return notices;
  }
}

// the one place it is defined, kept here for the files that import it from the diff
export { normText };

/** Lower-cased words for similarity; numbers keep their $ % . , so "3%" and "3.5%" differ. */
function words(text: string): string[] {
  return normText(text)
    .toLowerCase()
    .split(/[^\p{L}\p{N}$%.,]+/u)
    .filter(Boolean);
}

function countWords(text: string): number {
  const normalised = normText(text);
  return normalised ? normalised.split(' ').length : 0;
}

function blockSignature(block: DocBlock): string {
  return `${block.kind}|${block.style ?? ''}|${normText(block.text)}`;
}

/**
 * Each paragraph's words as a bag for `sortedBagSimilarity`: a number per
 * word (the same for the same word in either document), sorted. Words are
 * split once per comparison, not once per pair of paragraphs compared.
 */
interface WordBags {
  a: Int32Array[];
  b: Int32Array[];
}

function wordBags(a: DocModel, b: DocModel): WordBags {
  const ids = new Map<string, number>();
  const bag = (block: DocBlock): Int32Array => {
    const list = words(block.text);
    const out = new Int32Array(list.length);
    for (let k = 0; k < list.length; k++) {
      let id = ids.get(list[k]);
      if (id === undefined) {
        id = ids.size;
        ids.set(list[k], id);
      }
      out[k] = id;
    }
    return out.toSorted();
  };
  return { a: a.blocks.map(bag), b: b.blocks.map(bag) };
}

/** A deleted or inserted block, its index in the diff, and the paragraph it holds. */
interface MoveCandidate {
  index: number;
  paragraph: DocBlock;
  bag: Int32Array;
}

function moveCandidates(
  blocks: BlockDiff[],
  status: 'deleted' | 'inserted',
  model: DocModel,
  bags: Int32Array[],
): MoveCandidate[] {
  const out: MoveCandidate[] = [];
  blocks.forEach((block, index) => {
    const position = status === 'deleted' ? block.oldIndex : block.newIndex;
    if (block.status !== status || position === null) return;
    if (bags[position].length >= MOVE_MIN_WORDS)
      out.push({ index, paragraph: model.blocks[position], bag: bags[position] });
  });
  return out;
}

function addWordCounts(counts: DocCounts, segments: Segment[]): void {
  for (const segment of segments) {
    if (segment.op === 'ins') counts.wordsAdded += countWords(segment.text);
    if (segment.op === 'del') counts.wordsRemoved += countWords(segment.text);
  }
}

/** A deleted and an inserted paragraph found alike enough to be one moved. */
interface MovePair {
  from: MoveCandidate;
  to: MoveCandidate;
  similarity: number;
}

/**
 * Deleted and inserted paragraphs with the same kind and the same text
 * (whitespace aside): each deleted one takes the first such inserted one not
 * taken yet. Hashing the text finds them however many there are.
 */
function exactMoves(deleted: MoveCandidate[], inserted: MoveCandidate[]): MovePair[] {
  const byText = new Map<string, { list: MoveCandidate[]; next: number }>();
  for (const to of inserted) {
    const key = `${to.paragraph.kind}|${normText(to.paragraph.text)}`;
    const entry = byText.get(key);
    if (entry) entry.list.push(to);
    else byText.set(key, { list: [to], next: 0 });
  }
  const pairs: MovePair[] = [];
  for (const from of deleted) {
    const entry = byText.get(`${from.paragraph.kind}|${normText(from.paragraph.text)}`);
    if (entry && entry.next < entry.list.length)
      pairs.push({ from, to: entry.list[entry.next++], similarity: 1 });
  }
  return pairs;
}

/**
 * Each bag as a set for the prefix filter: the k-th occurrence of a word is
 * its own element, so the multiset similarity of two bags is the set
 * similarity of these (shared elements over all of them). Elements are
 * numbered rarest first, so a bag's first elements are its most telling.
 */
function rarestFirst(candidates: MoveCandidate[]): Int32Array[] {
  const occurrence = new Map<string, number>();
  const sets = candidates.map((candidate) => {
    const set = new Int32Array(candidate.bag.length);
    for (let k = 0; k < candidate.bag.length; k++) {
      // the bag is sorted, so equal words are adjacent
      const nth = k > 0 && candidate.bag[k - 1] === candidate.bag[k] ? set[k - 1] + 1 : 0;
      set[k] = nth;
    }
    return set.map((nth, k) => {
      const key = `${candidate.bag[k]}:${nth}`;
      let id = occurrence.get(key);
      if (id === undefined) {
        id = occurrence.size;
        occurrence.set(key, id);
      }
      return id;
    });
  });
  const frequency = new Int32Array(occurrence.size);
  for (const set of sets) for (const id of set) frequency[id]++;
  const order = Array.from({ length: occurrence.size }, (_, id) => id);
  order.sort((x, y) => frequency[x] - frequency[y] || x - y);
  const rank = new Int32Array(occurrence.size);
  order.forEach((id, r) => {
    rank[id] = r;
  });
  return sets.map((set) => set.map((id) => rank[id]).toSorted());
}

/** How many of a set's first elements two sets at least MOVE_SIMILARITY alike must share one of. */
function prefixLength(size: number): number {
  // one element more than the bound, against rounding
  return Math.min(size, size - Math.ceil(MOVE_SIMILARITY * size) + 2);
}

/**
 * Moved paragraphs whose wording changed: every deleted and inserted
 * paragraph at least MOVE_SIMILARITY alike, paired most alike first (ties in
 * document order), each paragraph at most once.
 *
 * Only pairs that share one of their rarest words are compared: two sets
 * that share none of the first `prefixLength` elements of either cannot be
 * alike enough. The comparisons draw on `work.moves`, shared out evenly
 * among the deleted paragraphs; each starts with the inserted paragraphs at
 * about its own place in the document. A deleted paragraph that used up its
 * share before comparing every candidate sets `work.movesCut`, and what it
 * was not compared with may stay deleted and inserted.
 */
/**
 * Pairs of a deleted and an inserted paragraph found alike, in typed arrays:
 * the move budget pays for millions of them, and an object a pair, or a
 * sort of them by a comparison function, takes several times the memory.
 * Each pair's similarity is kept as a level: a number for each different
 * value, of which there are few (ratios of word counts).
 */
class AlikePairs {
  from = new Int32Array(1024);
  to = new Int32Array(1024);
  level = new Int32Array(1024);
  readonly levels: number[] = [];
  private readonly levelOf = new Map<number, number>();
  length = 0;

  push(f: number, t: number, similarity: number): void {
    let level = this.levelOf.get(similarity);
    if (level === undefined) {
      level = this.levels.length;
      this.levels.push(similarity);
      this.levelOf.set(similarity, level);
    }
    if (this.length === this.from.length) {
      const size = this.length * 2;
      const from = new Int32Array(size);
      const to = new Int32Array(size);
      const levels = new Int32Array(size);
      from.set(this.from);
      to.set(this.to);
      levels.set(this.level);
      [this.from, this.to, this.level] = [from, to, levels];
    }
    this.from[this.length] = f;
    this.to[this.length] = t;
    this.level[this.length] = level;
    this.length++;
  }

  /** The pairs' places, most alike first, then in document order. */
  order(): Uint32Array {
    const { from, to, level, levels } = this;
    const ranked = levels.map((_, l) => l);
    ranked.sort((x, y) => levels[y] - levels[x]);
    const rank = new Int32Array(levels.length);
    ranked.forEach((l, r) => {
      rank[l] = r;
    });
    // by level, most alike first, keeping the order found in each: by deleted paragraph
    const start = new Int32Array(levels.length + 1);
    for (let k = 0; k < this.length; k++) start[rank[level[k]] + 1]++;
    for (let r = 0; r < levels.length; r++) start[r + 1] += start[r];
    const order = new Uint32Array(this.length);
    for (let k = 0; k < this.length; k++) order[start[rank[level[k]]]++] = k;
    // then, for one deleted paragraph at one level, the inserted ones in document order
    for (let g = 0; g < order.length;) {
      let h = g + 1;
      while (
        h < order.length &&
        level[order[h]] === level[order[g]] &&
        from[order[h]] === from[order[g]]
      )
        h++;
      if (h - g > 1) order.subarray(g, h).sort((x, y) => to[x] - to[y]);
      g = h;
    }
    return order;
  }
}

function similarMoves(
  deleted: MoveCandidate[],
  inserted: MoveCandidate[],
  work: DocWork,
): MovePair[] {
  if (!deleted.length || !inserted.length) return [];
  const sets = rarestFirst([...deleted, ...inserted]);
  const fromSets = sets.slice(0, deleted.length);
  const toSets = sets.slice(deleted.length);
  // inserted paragraphs by the first elements of their sets, in document order
  const postings = new Map<number, number[]>();
  toSets.forEach((set, t) => {
    for (let k = 0; k < prefixLength(set.length); k++) {
      const list = postings.get(set[k]);
      if (list) list.push(t);
      else postings.set(set[k], [t]);
    }
  });
  const found = new AlikePairs();
  const seen = new Int32Array(inserted.length).fill(-1);
  for (let f = 0; f < deleted.length; f++) {
    const share = Math.floor(Math.max(work.moves, 0) / (deleted.length - f));
    let spent = 0;
    const set = fromSets[f];
    const kind = deleted[f].paragraph.kind;
    scan: for (let k = 0; k < prefixLength(set.length); k++) {
      const list = postings.get(set[k]);
      if (!list) continue;
      // from the inserted paragraphs at about the same place in the document, round to the start
      const first = Math.floor((f / deleted.length) * list.length);
      for (let step = 0; step < list.length; step++) {
        if (spent >= share) {
          work.movesCut = true;
          break scan;
        }
        const t = list[(first + step) % list.length];
        spent++;
        if (seen[t] === f) continue;
        seen[t] = f;
        const other = toSets[t];
        if (inserted[t].paragraph.kind !== kind) continue;
        if (
          Math.min(set.length, other.length) <
          MOVE_SIMILARITY * Math.max(set.length, other.length)
        )
          continue;
        spent += set.length + other.length;
        const similarity = sortedBagSimilarity(set, other);
        if (similarity >= MOVE_SIMILARITY) found.push(f, t, similarity);
      }
    }
    work.moves -= spent;
  }
  const takenFrom = new Uint8Array(deleted.length);
  const takenTo = new Uint8Array(inserted.length);
  const pairs: MovePair[] = [];
  for (const k of found.order()) {
    const f = found.from[k];
    const t = found.to[k];
    if (takenFrom[f] || takenTo[t]) continue;
    takenFrom[f] = 1;
    takenTo[t] = 1;
    pairs.push({ from: deleted[f], to: inserted[t], similarity: found.levels[found.level[k]] });
  }
  return pairs;
}

/** Pair deleted and inserted paragraphs that are the same paragraph in a new place. */
function detectMoves(
  blocks: BlockDiff[],
  a: DocModel,
  b: DocModel,
  bags: WordBags,
  work: DocWork,
): void {
  // the merge's identity first (moves.ts, the twenty-fourth round): a block of any kind and length by
  // its wording, once each side; most of its words for a long one; and a short heading or an empty
  // paragraph beside a block that moved with it. The diff and the merge then read one edit alike.
  const paired = new Set<number>();
  const mark = (from: number, to: number, edited: boolean, oldText: string, newText: string) => {
    blocks[from].move = { to, edited };
    blocks[to].move = { from, edited };
    paired.add(from).add(to);
    if (edited) blocks[to].segments = wordSegments(oldText, newText, work);
  };
  const deletedAt = new Map<number, number>();
  const insertedAt = new Map<number, number>();
  blocks.forEach((block, index) => {
    if (block.status === 'deleted' && block.oldIndex !== null) deletedAt.set(block.oldIndex, index);
    if (block.status === 'inserted' && block.newIndex !== null)
      insertedAt.set(block.newIndex, index);
  });
  if (deletedAt.size && insertedAt.size)
    for (const move of paragraphMoves(a, b, layoutOf(blocks, a.blocks.length))) {
      const from = deletedAt.get(move.base);
      const to = insertedAt.get(move.index);
      if (from === undefined || to === undefined) continue;
      const [oldText, newText] = [a.blocks[move.base].text, b.blocks[move.index].text];
      mark(from, to, move.edited || oldText !== newText, oldText, newText);
    }
  // then what is left by this comparison's own rule: 60% alike, within the move budget
  const deleted = moveCandidates(blocks, 'deleted', a, bags.a).filter(
    (one) => !paired.has(one.index),
  );
  const inserted = moveCandidates(blocks, 'inserted', b, bags.b).filter(
    (one) => !paired.has(one.index),
  );
  const exact = exactMoves(deleted, inserted);
  for (const { from, to } of exact) paired.add(from.index).add(to.index);
  const similar = similarMoves(
    deleted.filter((from) => !paired.has(from.index)),
    inserted.filter((to) => !paired.has(to.index)),
    work,
  );
  for (const { from, to, similarity } of [...exact, ...similar]) {
    const oldText = from.paragraph.text;
    const newText = to.paragraph.text;
    mark(from.index, to.index, similarity < 1 || oldText !== newText, oldText, newText);
  }
}

/**
 * The later version seen from the earlier one, as the merge sees a side
 * (merge.ts `sideLayout`): where each earlier block went (-1 deleted), and the
 * blocks inserted before each earlier one (its index; the length for the end).
 */
function layoutOf(blocks: BlockDiff[], baseLength: number): MoveLayout {
  const indexOf = Array.from({ length: baseLength }, () => -1);
  const insertedBefore = new Map<number, number[]>();
  let next = baseLength;
  for (let i = blocks.length - 1; i >= 0; i--) {
    const { oldIndex, newIndex } = blocks[i];
    if (oldIndex !== null) {
      next = oldIndex;
      if (newIndex !== null) indexOf[oldIndex] = newIndex;
    } else if (newIndex !== null) {
      const list = insertedBefore.get(next);
      if (list) list.push(newIndex);
      else insertedBefore.set(next, [newIndex]);
    }
  }
  for (const list of insertedBefore.values()) list.reverse();
  return { indexOf, insertedBefore };
}

/**
 * The counts, from the blocks the diff lists (review 9, item 12): every
 * paragraph modified, added or removed, an empty one too, and each move once
 * (its words only when it was reworded too).
 */
function countsOf(blocks: BlockDiff[]): DocCounts {
  const counts: DocCounts = {
    modified: 0,
    inserted: 0,
    deleted: 0,
    moved: 0,
    wordsAdded: 0,
    wordsRemoved: 0,
  };
  for (const block of blocks) {
    if (block.status === 'same') continue;
    if (block.status === 'modified') counts.modified++;
    else if (block.move?.from !== undefined) {
      counts.moved++;
      if (!block.move.edited) continue;
    } else if (block.move?.to !== undefined) continue;
    else if (block.status === 'inserted') counts.inserted++;
    else counts.deleted++;
    addWordCounts(counts, block.segments);
  }
  return counts;
}

/** The tracked changes a document arrived with, in words, with who made them. */
function trackedText(model: DocModel): string {
  if (!model.tracked) return 'no tracked changes';
  const { insertions, deletions, authors } = model.tracked;
  const by = authors.length ? ` by ${authors.map((author) => `“${author}”`).join(', ')}` : '';
  return `${plural(insertions, 'insertion')} and ${plural(deletions, 'deletion')} tracked${by}`;
}

/**
 * What two documents' models hold differently that no block or list says
 * (review 9, item 12): the tracked changes a document arrived with; else the
 * markup of paragraphs that read and look the same (a bookmark, the cuts
 * between runs), which the merge carries (merge.ts keeps to DocBlock.shape)
 * and a reader does not see. Tracked changes explain such markup, so with
 * them the markup is not named again.
 */
function docAlsoDifferent(a: DocModel, b: DocModel, blocks: BlockDiff[]): string[] {
  // what the packages hold differently beyond the models, block by block as aligned (residue.ts)
  const pairs = blocks.flatMap((block) => {
    const to = block.newIndex ?? block.move?.to;
    return block.oldIndex === null || to === null || to === undefined
      ? []
      : [{ a: block.oldIndex, b: to }];
  });
  const own = modelAlsoDifferent(a, b, blocks);
  const packages = docResidueDifferences(
    a.residue,
    b.residue,
    pairs,
    trackedText(a) !== trackedText(b),
  );
  return [...own, ...packages];
}

function modelAlsoDifferent(a: DocModel, b: DocModel, blocks: BlockDiff[]): string[] {
  if (trackedText(a) !== trackedText(b)) return [`${trackedText(b)} (was ${trackedText(a)})`];
  let markup = 0;
  for (const block of blocks)
    if (
      block.status === 'same' &&
      block.oldIndex !== null &&
      block.newIndex !== null &&
      a.blocks[block.oldIndex].shape !== b.blocks[block.newIndex].shape &&
      // a text box's text, which its shape holds, is named by the residue
      (a.blocks[block.oldIndex].boxText ?? '') === (b.blocks[block.newIndex].boxText ?? '')
    )
      markup++;
  return markup
    ? [
        `the markup of ${plural(markup, 'paragraph')} that read${markup === 1 ? 's' : ''} and look${markup === 1 ? 's' : ''} the same (bookmarks, how the text is cut into runs)`,
      ]
    : [];
}

/** Align paragraphs with word bags already made, drawing on `budget`. */
/** A paragraph on one side only. */
function unpaired(pair: AlignPair | undefined): boolean {
  return pair !== undefined && (pair.a === null || pair.b === null);
}

/**
 * Where all that changed between two kept paragraphs is one empty paragraph
 * out and one paragraph in, it is the same paragraph typed into (or cleared):
 * a change, not an insertion. Word similarity cannot pair them, an empty
 * paragraph having no words.
 */
function pairBlankParagraphs(pairs: AlignPair[], a: DocModel, b: DocModel): AlignPair[] {
  const out: AlignPair[] = [];
  for (let k = 0; k < pairs.length; k++) {
    const first = pairs[k];
    const second = pairs[k + 1];
    if (
      unpaired(first) &&
      unpaired(second) &&
      !unpaired(out.at(-1)) &&
      !unpaired(pairs[k + 2]) &&
      (first.a === null) !== (second.a === null)
    ) {
      const from = must(first.a ?? second.a, 'one of the two is a deleted paragraph');
      const to = must(first.b ?? second.b, 'one of the two is an inserted paragraph');
      const before = a.blocks[from];
      const after = b.blocks[to];
      if (
        before.kind === 'p' &&
        after.kind === 'p' &&
        (!normText(before.text) || !normText(after.text))
      ) {
        out.push({ a: from, b: to, kind: 'similar' });
        k++;
        continue;
      }
    }
    out.push(first);
  }
  return out;
}

function alignWithBags(a: DocModel, b: DocModel, bags: WordBags, budget: AlignBudget): AlignPair[] {
  return pairBlankParagraphs(
    alignSequences(a.blocks.map(blockSignature), b.blocks.map(blockSignature), {
      similarity: (i, j) =>
        a.blocks[i].kind !== b.blocks[j].kind ? 0 : sortedBagSimilarity(bags.a[i], bags.b[j]),
      weightA: (i) => bags.a[i].length,
      weightB: (j) => bags.b[j].length,
      budget,
      threshold: PARAGRAPH_THRESHOLD,
      equalGapThreshold: PARAGRAPH_EQUAL_GAP_THRESHOLD,
    }),
    a,
    b,
  );
}

/**
 * Align the paragraphs of two versions: identical paragraphs first, then the
 * gaps by word similarity. `work` is the comparison's budget, when it has
 * one; a fresh budget otherwise.
 */
export function alignBlocks(a: DocModel, b: DocModel, work: DocWork = new DocWork()): AlignPair[] {
  return alignWithBags(a, b, wordBags(a, b), work.align);
}

/** Words and the whitespace between them, as separate tokens. */
function tokens(text: string): string[] {
  return text.split(/(\s+)/).filter((token) => token !== '');
}

function segmentOp(part: { added?: boolean; removed?: boolean }): Segment['op'] {
  if (part.added) return 'ins';
  if (part.removed) return 'del';
  return 'eq';
}

/** Thrown by the word comparison when the budget is spent, to stop the search. */
const SPENT = Symbol('word diff budget spent');

type Part = { value: string[]; added?: boolean; removed?: boolean };

/**
 * The word changes from `before` to `after`, or undefined when finding them
 * would compare more words than `allowed` or make more than MAX_WORD_EDITS
 * changes. Returns how many comparisons it made either way.
 */
function boundedDiff(
  before: string[],
  after: string[],
  allowed: number,
): { parts: Part[] | undefined; spent: number } {
  let spent = 0;
  try {
    const parts = diffArrays(before, after, {
      maxEditLength: MAX_WORD_EDITS,
      comparator: (left: string, right: string) => {
        if (++spent > allowed) throw SPENT;
        return left === right;
      },
    });
    return { parts, spent };
  } catch (error) {
    if (error !== SPENT) throw error;
    return { parts: undefined, spent };
  }
}

/**
 * Word-level redline. Tokens are whole whitespace-delimited words (punctuation
 * stays attached), so “(3%)” -> “(3.5%)” reads as one replaced word, the way a
 * lawyer would mark it up, rather than an inserted “.5”.
 *
 * The words both versions start and end with are equal; the stretch between
 * is diffed, drawing comparisons and changes from `work` (the comparison's
 * budget, or a fresh one). When it would run past either, the stretch is
 * shown as one replaced passage.
 */
export function wordSegments(
  before: string,
  after: string,
  work: DocWork = new DocWork(),
): Segment[] {
  const tokensBefore = tokens(before);
  const tokensAfter = tokens(after);
  let start = 0;
  while (
    start < tokensBefore.length &&
    start < tokensAfter.length &&
    tokensBefore[start] === tokensAfter[start]
  )
    start++;
  let endBefore = tokensBefore.length;
  let endAfter = tokensAfter.length;
  while (
    endBefore > start &&
    endAfter > start &&
    tokensBefore[endBefore - 1] === tokensAfter[endAfter - 1]
  ) {
    endBefore--;
    endAfter--;
  }
  const removed = tokensBefore.slice(start, endBefore);
  const added = tokensAfter.slice(start, endAfter);
  let parts: Part[] | undefined;
  if (!removed.length || !added.length)
    parts = [
      { value: removed, removed: true },
      { value: added, added: true },
    ];
  else {
    const found = boundedDiff(removed, added, work.words);
    work.words -= Math.min(found.spent, work.words);
    parts = found.parts;
    const changes = parts?.filter((part) => part.added || part.removed).length ?? 0;
    // a replaced passage is two changes, so only more than that can be over
    if (changes > 2 && changes > work.changes) parts = undefined;
    if (!parts) {
      work.replacedWhole++;
      parts = [
        { value: removed, removed: true },
        { value: added, added: true },
      ];
    }
  }
  const out: Segment[] = [];
  const add = (op: Segment['op'], text: string): void => {
    if (!text) return;
    const last = out.at(-1);
    if (last && last.op === op) last.text += text;
    else out.push({ op, text });
  };
  add('eq', tokensBefore.slice(0, start).join(''));
  for (const part of parts) add(segmentOp(part), part.value.join(''));
  add('eq', tokensBefore.slice(endBefore).join(''));
  // show deletions before insertions within a replaced run
  for (let i = 0; i + 1 < out.length; i++) {
    if (out[i].op === 'ins' && out[i + 1].op === 'del') [out[i], out[i + 1]] = [out[i + 1], out[i]];
  }
  for (const segment of out) if (segment.op !== 'eq') work.changes--;
  return out;
}

/** For each block, the nearest heading at or above it. */
export function sectionLabels(model: DocModel): (string | undefined)[] {
  let current: string | undefined;
  return model.blocks.map((block) => {
    if (block.level !== undefined && block.level > 0)
      current = normText(block.text).slice(0, SECTION_LABEL_LENGTH);
    return current;
  });
}

export function diffDocs(a: DocModel, b: DocModel): DocDiff {
  const work = new DocWork();
  const bags = wordBags(a, b);
  const sectionsA = sectionLabels(a);
  const sectionsB = sectionLabels(b);
  const blocks = alignWithBags(a, b, bags, work.align).map((pair): BlockDiff => {
    if (pair.a === null) {
      const text = b.blocks[pair.b].text;
      return {
        status: 'inserted',
        oldIndex: null,
        newIndex: pair.b,
        segments: [{ op: 'ins', text }],
        section: sectionsB[pair.b],
      };
    }
    if (pair.b === null) {
      const text = a.blocks[pair.a].text;
      return {
        status: 'deleted',
        oldIndex: pair.a,
        newIndex: null,
        segments: [{ op: 'del', text }],
        section: sectionsA[pair.a],
      };
    }
    const before = a.blocks[pair.a];
    const after = b.blocks[pair.b];
    const styleChanged = (before.style ?? '') !== (after.style ?? '');
    // reformatted as a reader sees it (DocBlock.look; a model built by hand has its shape only)
    const formatChanged =
      before.kind !== after.kind || (before.look ?? before.shape) !== (after.look ?? after.shape);
    if (before.text === after.text && !styleChanged && !formatChanged) {
      return {
        status: 'same',
        oldIndex: pair.a,
        newIndex: pair.b,
        segments: [{ op: 'eq', text: after.text }],
        section: sectionsB[pair.b],
      };
    }
    const segments = wordSegments(before.text, after.text, work);
    return {
      status: 'modified',
      oldIndex: pair.a,
      newIndex: pair.b,
      segments,
      styleChanged: styleChanged || undefined,
      ...(formatChanged ? { formatChanged: true as const } : {}),
      section: sectionsB[pair.b],
    };
  });
  detectMoves(blocks, a, b, bags, work);
  const counts = countsOf(blocks);
  const diff: DocDiff = { blocks, counts, summary: summarizeDoc(counts) };
  if (a.headersFooters || b.headersFooters || a.notes || b.notes) {
    const map = new Map<number, number>();
    for (const block of blocks) {
      if (block.oldIndex === null) continue;
      const to = block.newIndex ?? block.move?.to;
      if (to !== undefined && to !== null) map.set(block.oldIndex, to);
    }
    const items = diffDocItems(a, b, (block) => map.get(block));
    diff.headersFooters = items.headersFooters;
    diff.notes = items.notes;
    const said = summarizeDocItems(items);
    if (said) diff.summary = diff.summary === NO_CHANGES ? said : `${diff.summary}; ${said}`;
  }
  const others = docAlsoDifferent(a, b, blocks);
  if (others.length) {
    diff.alsoDifferent = others;
    const said = `also different: ${others.join('; ')}`;
    diff.summary = diff.summary === NO_CHANGES ? said : `${diff.summary}; ${said}`;
  }
  counts.items = (diff.headersFooters?.length ?? 0) + (diff.notes?.length ?? 0);
  counts.alsoDifferent = diff.alsoDifferent?.length ?? 0;
  counts.changes =
    counts.modified +
    counts.inserted +
    counts.deleted +
    counts.moved +
    counts.items +
    counts.alsoDifferent;
  // what the reader could not represent in either version comes first
  const notices = [...new Set([...(a.notices ?? []), ...(b.notices ?? []), ...work.notices()])];
  if (notices.length) diff.notices = notices;
  return diff;
}

/** One line for a change list header, e.g. "2 paragraphs changed, 1 added (+14 / −3 words)". */
function summarizeDoc(counts: DocCounts): string {
  const parts: string[] = [];
  if (counts.modified) parts.push(`${plural(counts.modified, 'paragraph')} changed`);
  if (counts.inserted) parts.push(`${counts.inserted} added`);
  if (counts.deleted) parts.push(`${counts.deleted} removed`);
  if (counts.moved) parts.push(`${counts.moved} moved`);
  if (!parts.length) return NO_CHANGES;
  return `${parts.join(', ')} (+${counts.wordsAdded} / −${counts.wordsRemoved} words)`;
}
