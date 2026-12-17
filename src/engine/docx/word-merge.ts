/**
 * Two edits to one paragraph, combined word by word (diff plan E7). Main and
 * the draft each reworded the paragraph; where the words each changed are
 * apart, with at least one word neither changed between them, the merged
 * paragraph holds both edits instead of asking which to keep. Anything
 * closer (the same words, words side by side, or two insertions at one
 * place) is still a conflict.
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
