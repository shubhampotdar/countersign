/**
 * Document diff: align paragraphs (exact text first, then by word similarity),
 * then a word-level diff inside paragraphs that changed. Output is what a
 * redline view needs: per block, equal/inserted/deleted word segments.
 */
import { diffArrays } from 'diff';
import { alignSequences, bagSimilarity, type AlignPair } from '../common/align';
import { plural } from '../common/text';
import type { DocBlock, DocModel } from './parse';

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

export interface DocDiff {
  blocks: BlockDiff[];
  counts: {
    modified: number;
    inserted: number;
    deleted: number;
    moved: number;
    wordsAdded: number;
    wordsRemoved: number;
  };
  summary: string;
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

/** Text with runs of whitespace collapsed to one space and the ends trimmed. */
export function normText(text: string): string {
  return text.replace(/\s+/g, ' ').trim();
}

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

/** A deleted or inserted block, its index in the diff, and the paragraph it holds. */
interface MoveCandidate {
  index: number;
  paragraph: DocBlock;
}

function moveCandidates(
  blocks: BlockDiff[],
  status: 'deleted' | 'inserted',
  model: DocModel,
): MoveCandidate[] {
  const out: MoveCandidate[] = [];
  blocks.forEach((block, index) => {
    const position = status === 'deleted' ? block.oldIndex : block.newIndex;
    if (block.status !== status || position === null) return;
    const paragraph = model.blocks[position];
    if (words(paragraph.text).length >= MOVE_MIN_WORDS) out.push({ index, paragraph });
  });
  return out;
}

function addWordCounts(counts: DocCounts, segments: Segment[]): void {
  for (const segment of segments) {
    if (segment.op === 'ins') counts.wordsAdded += countWords(segment.text);
    if (segment.op === 'del') counts.wordsRemoved += countWords(segment.text);
  }
}

/** Pair deleted and inserted paragraphs that are the same paragraph in a new place. */
function detectMoves(blocks: BlockDiff[], a: DocModel, b: DocModel, counts: DocCounts): void {
  const deleted = moveCandidates(blocks, 'deleted', a);
  const inserted = moveCandidates(blocks, 'inserted', b);
  const pairs: Array<{ from: MoveCandidate; to: MoveCandidate; similarity: number }> = [];
  for (const from of deleted) {
    for (const to of inserted) {
      if (from.paragraph.kind !== to.paragraph.kind) continue;
      const similarity =
        normText(from.paragraph.text) === normText(to.paragraph.text)
          ? 1
          : bagSimilarity(words(from.paragraph.text), words(to.paragraph.text));
      if (similarity >= MOVE_SIMILARITY) pairs.push({ from, to, similarity });
    }
  }
  pairs.sort((p, q) => q.similarity - p.similarity);
  const used = new Set<number>();
  for (const { from, to, similarity } of pairs) {
    if (used.has(from.index) || used.has(to.index)) continue;
    used.add(from.index);
    used.add(to.index);
    const oldText = from.paragraph.text;
    const newText = to.paragraph.text;
    const edited = similarity < 1 || oldText !== newText;
    blocks[from.index].move = { to: to.index, edited };
    blocks[to.index].move = { from: from.index, edited };
    if (edited) blocks[to.index].segments = wordSegments(oldText, newText);
    counts.moved++;
    counts.inserted--;
    counts.deleted--;
    counts.wordsAdded -= countWords(newText);
    counts.wordsRemoved -= countWords(oldText);
    if (edited) addWordCounts(counts, blocks[to.index].segments);
  }
}

/** Align the paragraphs of two versions: identical paragraphs first, then the gaps by word similarity. */
export function alignBlocks(a: DocModel, b: DocModel): AlignPair[] {
  const wordsA = a.blocks.map((block) => words(block.text));
  const wordsB = b.blocks.map((block) => words(block.text));
  return alignSequences(a.blocks.map(blockSignature), b.blocks.map(blockSignature), {
    similarity: (i, j) =>
      a.blocks[i].kind !== b.blocks[j].kind ? 0 : bagSimilarity(wordsA[i], wordsB[j]),
    threshold: PARAGRAPH_THRESHOLD,
    equalGapThreshold: PARAGRAPH_EQUAL_GAP_THRESHOLD,
  });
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

/**
 * Word-level redline. Tokens are whole whitespace-delimited words (punctuation
 * stays attached), so “(3%)” -> “(3.5%)” reads as one replaced word, the way a
 * lawyer would mark it up, rather than an inserted “.5”.
 */
export function wordSegments(before: string, after: string): Segment[] {
  const out: Segment[] = [];
  for (const part of diffArrays(tokens(before), tokens(after))) {
    const op = segmentOp(part);
    const text = part.value.join('');
    const last = out.at(-1);
    if (last && last.op === op) last.text += text;
    else out.push({ op, text });
  }
  // show deletions before insertions within a replaced run
  for (let i = 0; i + 1 < out.length; i++) {
    if (out[i].op === 'ins' && out[i + 1].op === 'del') [out[i], out[i + 1]] = [out[i + 1], out[i]];
  }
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
  const sectionsA = sectionLabels(a);
  const sectionsB = sectionLabels(b);
  const counts: DocCounts = {
    modified: 0,
    inserted: 0,
    deleted: 0,
    moved: 0,
    wordsAdded: 0,
    wordsRemoved: 0,
  };
  const blocks = alignBlocks(a, b).map((pair): BlockDiff => {
    if (pair.a === null) {
      const text = b.blocks[pair.b].text;
      if (normText(text)) {
        counts.inserted++;
        counts.wordsAdded += countWords(text);
      }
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
      if (normText(text)) {
        counts.deleted++;
        counts.wordsRemoved += countWords(text);
      }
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
    if (before.text === after.text && !styleChanged) {
      return {
        status: 'same',
        oldIndex: pair.a,
        newIndex: pair.b,
        segments: [{ op: 'eq', text: after.text }],
        section: sectionsB[pair.b],
      };
    }
    counts.modified++;
    const segments = wordSegments(before.text, after.text);
    addWordCounts(counts, segments);
    return {
      status: 'modified',
      oldIndex: pair.a,
      newIndex: pair.b,
      segments,
      styleChanged: styleChanged || undefined,
      section: sectionsB[pair.b],
    };
  });
  detectMoves(blocks, a, b, counts);
  return { blocks, counts, summary: summarizeDoc(counts) };
}

/** One line for a change list header, e.g. "2 paragraphs changed, 1 added (+14 / −3 words)". */
function summarizeDoc(counts: DocCounts): string {
  const parts: string[] = [];
  if (counts.modified) parts.push(`${plural(counts.modified, 'paragraph')} changed`);
  if (counts.inserted) parts.push(`${counts.inserted} added`);
  if (counts.deleted) parts.push(`${counts.deleted} removed`);
  if (counts.moved) parts.push(`${counts.moved} moved`);
  if (!parts.length) return 'No changes';
  return `${parts.join(', ')} (+${counts.wordsAdded} / −${counts.wordsRemoved} words)`;
}
