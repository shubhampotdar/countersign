/**
 * Two edits to one paragraph, combined word by word (diff plan E7). Main and
 * the draft each reworded the paragraph; where each side's edits are in
 * sentences the other side did not touch, the merged paragraph holds both
 * edits instead of asking which to keep. Two edits in one sentence are
 * asked about, however far apart their words are: each side wrote its
 * sentence whole, and the two together can say what neither wrote ("may not
 * sublicense … to any Affiliate", the nineteenth review, should 5).
 *
 * Words are the tokens the comparison uses (runs of spaces, and runs of
 * anything else), so an edit is a run of whole words. The draft's edits are
 * given as places in Main's text, so the writer lays them on Main's
 * paragraph and keeps its runs, notes and bookmarks (write.ts).
 */

/** One of the draft's edits laid on Main's text: the characters [from, to) become `text`. */
export interface TextEdit {
  from: number;
  to: number;
  text: string;
}

/** A side's change to the starting point's words: tokens [from, to) become `tokens`. */
interface Hunk {
  from: number;
  to: number;
  tokens: string[];
}

/** Most token pairs compared in one paragraph: past it, the paragraph is not combined. */
const MOST_COMPARED = 4_000_000;

const tokensOf = (text: string): string[] => text.split(/(\s+)/).filter((token) => token !== '');
const isWord = (token: string): boolean => !/^\s+$/.test(token);

/** The changes that make `after` from `before`, as hunks over `before`'s tokens; undefined when too costly. */
function hunksOf(before: string[], after: string[]): Hunk[] | undefined {
  let start = 0;
  while (start < before.length && start < after.length && before[start] === after[start]) start++;
  let endBefore = before.length;
  let endAfter = after.length;
  while (endBefore > start && endAfter > start && before[endBefore - 1] === after[endAfter - 1]) {
    endBefore--;
    endAfter--;
  }
  const a = before.slice(start, endBefore);
  const b = after.slice(start, endAfter);
  if (!a.length && !b.length) return [];
  if (a.length * b.length > MOST_COMPARED) return undefined;
  // longest common subsequence, from the end, so the walk from the start reads it forwards
  const width = b.length + 1;
  const lcs = new Uint32Array((a.length + 1) * width);
  for (let i = a.length - 1; i >= 0; i--)
    for (let j = b.length - 1; j >= 0; j--)
      lcs[i * width + j] =
        a[i] === b[j]
          ? lcs[(i + 1) * width + j + 1] + 1
          : Math.max(lcs[(i + 1) * width + j], lcs[i * width + j + 1]);
  const hunks: Hunk[] = [];
  let open: Hunk | undefined;
  let i = 0;
  let j = 0;
  const close = () => {
    if (open) hunks.push(open);
    open = undefined;
  };
  while (i < a.length || j < b.length) {
    if (i < a.length && j < b.length && a[i] === b[j]) {
      close();
      i++;
      j++;
    } else if (
      j < b.length &&
      (i === a.length || lcs[i * width + j + 1] >= lcs[(i + 1) * width + j])
    ) {
      open ??= { from: start + i, to: start + i, tokens: [] };
      open.tokens.push(b[j]);
      j++;
    } else {
      open ??= { from: start + i, to: start + i, tokens: [] };
      i++;
      open.to = start + i;
    }
  }
  close();
  return hunks;
}

/** Shortened words whose full stop ends no sentence. */
const ABBREVIATION =
  /^(?:[([“"‘']*)(?:[A-Z]|Mr|Mrs|Ms|Dr|Prof|St|Mt|Rev|Hon|Messrs|Bros|Pty|No|Nos|vs|etc|e\.g|i\.e|cf|Inc|Ltd|Co|Corp|plc|Art|Arts|Sec|Cl|para|paras|Sch|p|pp|approx|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)\.$/i;

/** A dotted run: letters with full stops between (a.m., U.K., e.g.), which ends no sentence. */
const DOTTED = /\p{L}\.\p{L}/u;

/**
 * How a sentence starts: a capital letter, an opening quote, or an opening
 * bracket with a capital letter directly after it; "(a)" and "(i)" start a
 * list item, not a sentence (the twentieth review, settled with the coordinator).
 */
const SENTENCE_START = /^(?:[\p{Lu}“"‘']|[([]\p{Lu})/u;

/**
 * Whether a word ends a sentence: a full stop, question or exclamation mark,
 * then closing quotes or brackets; not after a known abbreviation or a dotted
 * run; and the next word (`next`, undefined at the paragraph's end) starts a
 * sentence. Before, any stop did: "a.m.", "U.K." and "per cent." split a
 * sentence in two, and two edits within it were combined without asking (the
 * twentieth review: 251 of 48,740 real paragraphs split mid-sentence). The
 * abbreviation and dotted tests read the word without its closing marks
 * ("etc.)", "Co.”": the twenty-first review). When in doubt it is no end,
 * and the paragraph is asked.
 */
export function endsSentence(token: string, next: string | undefined): boolean {
  const bare = token.replace(/[)\]”"’']+$/, '');
  return (
    isWord(token) &&
    /[.!?…][)\]”"’']*$/.test(token) &&
    !ABBREVIATION.test(bare) &&
    !DOTTED.test(bare) &&
    (next === undefined || SENTENCE_START.test(next))
  );
}

/** The first word of `tokens` from `from` on, if any. */
function wordFrom(tokens: readonly string[], from: number): string | undefined {
  for (let k = from; k < tokens.length; k++) if (isWord(tokens[k])) return tokens[k];
  return undefined;
}

/** For each of `words`, whether it ends a sentence, the word after the last being `after`. */
const sentenceEnds = (words: readonly string[], after: string | undefined): boolean[] =>
  words.map((word, k) => endsSentence(word, k + 1 < words.length ? words[k + 1] : after));

/** Each of the starting point's tokens' sentence, counted from 0. */
function sentencesOf(tokens: string[]): number[] {
  const out: number[] = [];
  let sentence = 0;
  for (const [k, token] of tokens.entries()) {
    out.push(sentence);
    if (isWord(token) && endsSentence(token, wordFrom(tokens, k + 1))) sentence++;
  }
  return out;
}

/**
 * The sentences of the starting point a hunk touches, first to last; none
 * for whole sentences inserted between two. Those of the words it replaces,
 * or for an insertion, the sentence it goes into (the next one, after a
 * sentence's end); and the next one too where the hunk adds, takes away or
 * moves a sentence's end, unless it takes away whole sentences.
 */
function sentenceSpan(hunk: Hunk, base: string[], sentence: number[]): [number, number] | null {
  const last = sentence.length ? sentence[sentence.length - 1] : 0;
  const at = (k: number) => (k < sentence.length ? sentence[k] : last);
  const removed = base.slice(hunk.from, hunk.to).filter(isWord);
  const added = hunk.tokens.filter(isWord);
  // what follows the hunk in the starting point, for its last word
  const after = wordFrom(base, hunk.to);
  const ends = (words: string[]) => sentenceEnds(words, after).filter(Boolean).length;
  const lastEnds = (words: string[]) => sentenceEnds(words, after).at(-1) === true;
  // where the hunk starts: after a sentence's end (or at the paragraph's start)?
  let p = hunk.from - 1;
  while (p >= 0 && !isWord(base[p])) p--;
  const atStart = p < 0 || endsSentence(base[p], wordFrom(base, p + 1));
  // whole sentences inserted or taken away, at a sentence's start
  if (atStart && !removed.length && lastEnds(added)) return null;
  const first = hunk.from < hunk.to || atStart ? at(hunk.from) : sentence[p];
  let end = hunk.from < hunk.to ? at(hunk.to - 1) : first;
  if (!(atStart && !added.length && lastEnds(removed)))
    if (ends(removed) !== ends(added) || lastEnds(removed) !== lastEnds(added))
      end = Math.min(end + 1, last);
  return [first, end];
}

/** Whether two hunks are apart: a word of the starting point neither changed stands between them. */
function apart(x: Hunk, y: Hunk, base: string[]): boolean {
  const [first, second] = x.from <= y.from ? [x, y] : [y, x];
  if (second.from < first.to) return false;
  if (first.from === second.from && first.to === second.to) return false;
  for (let k = first.to; k < second.from; k++) if (isWord(base[k])) return true;
  return false;
}

/**
 * The paragraph with both sides' edits, and the draft's edits as places in
 * Main's text; undefined when any edit of one side is not apart from every
 * edit of the other, or the comparison would cost too much.
 */
export function combineWords(
  base: string,
  main: string,
  draft: string,
): { text: string; edits: TextEdit[] } | undefined {
  const baseTokens = tokensOf(base);
  const ours = hunksOf(baseTokens, tokensOf(main));
  const theirs = hunksOf(baseTokens, tokensOf(draft));
  if (!ours?.length || !theirs?.length) return undefined;
  for (const x of ours) for (const y of theirs) if (!apart(x, y, baseTokens)) return undefined;
  // and in different sentences: two edits in one sentence are asked about
  const sentence = sentencesOf(baseTokens);
  const touched = new Set<number>();
  for (const x of ours) {
    const [first, end] = sentenceSpan(x, baseTokens, sentence) ?? [0, -1];
    for (let k = first; k <= end; k++) touched.add(k);
  }
  for (const y of theirs) {
    const [first, end] = sentenceSpan(y, baseTokens, sentence) ?? [0, -1];
    for (let k = first; k <= end; k++) if (touched.has(k)) return undefined;
  }
  // Main's text by the starting point's tokens: where each starts in Main's text
  const startInMain: number[] = [];
  let at = 0;
  let k = 0;
  for (const hunk of ours) {
    for (; k < hunk.from; k++) {
      startInMain[k] = at;
      at += baseTokens[k].length;
    }
    // tokens Main replaced have no place of their own: the draft's edits never touch them
    for (; k < hunk.to; k++) startInMain[k] = at;
    at += hunk.tokens.join('').length;
  }
  for (; k <= baseTokens.length; k++) {
    startInMain[k] = at;
    at += baseTokens[k]?.length ?? 0;
  }
  const edits = theirs.map((hunk): TextEdit => ({
    from: startInMain[hunk.from],
    to: startInMain[hunk.from] + baseTokens.slice(hunk.from, hunk.to).join('').length,
    text: hunk.tokens.join(''),
  }));
  return { text: applyEdits(main, edits), edits };
}

/** `text` with `edits` (in order, apart) applied. */
export function applyEdits(text: string, edits: readonly TextEdit[]): string {
  let out = '';
  let from = 0;
  for (const edit of edits) {
    out += text.slice(from, edit.from) + edit.text;
    from = edit.to;
  }
  return out + text.slice(from);
}
