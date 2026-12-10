/**
 * Which words changed between two short texts (a defined name's formula, a footer, a note), for
 * marking them in place. Words and the spaces between them are compared as tokens, by longest
 * common subsequence; texts too long to compare cheaply are marked as changed whole.
 */

export interface WordPart {
  text: string;
  changed: boolean;
}

/** Each part with where it starts in its text, which tells parts apart however often a word recurs. */
export function withOffsets(parts: readonly WordPart[]): (WordPart & { at: number })[] {
  let at = 0;
  return parts.map((part) => {
    const start = at;
    at += part.text.length;
    return { ...part, at: start };
  });
}

/** Past this many token pairs the comparison costs more than marking the whole text tells. */
const MAX_PAIRS = 250_000;

function tokens(text: string): string[] {
  return text.match(/\s+|[^\s]+/g) ?? [];
}

/** Adjacent tokens with the same mark become one part. */
function joined(parts: readonly WordPart[]): WordPart[] {
  const out: WordPart[] = [];
  for (const part of parts) {
    const last = out.at(-1);
    if (last && last.changed === part.changed) last.text += part.text;
    else out.push({ ...part });
  }
  return out;
}

export function wordDiff(before: string, after: string): { before: WordPart[]; after: WordPart[] } {
  const a = tokens(before);
  const b = tokens(after);
  if (a.length * b.length > MAX_PAIRS) {
    return { before: [{ text: before, changed: true }], after: [{ text: after, changed: true }] };
  }
  // common[i][j]: the longest common run of a[i..] and b[j..]
  const common = Array.from({ length: a.length + 1 }, () =>
    Array.from({ length: b.length + 1 }, () => 0),
  );
  for (let i = a.length - 1; i >= 0; i--) {
    for (let j = b.length - 1; j >= 0; j--) {
      common[i][j] =
        a[i] === b[j] ? common[i + 1][j + 1] + 1 : Math.max(common[i + 1][j], common[i][j + 1]);
    }
  }
  const left: WordPart[] = [];
  const right: WordPart[] = [];
  let i = 0;
  let j = 0;
  while (i < a.length && j < b.length) {
    if (a[i] === b[j]) {
      left.push({ text: a[i++], changed: false });
      right.push({ text: b[j++], changed: false });
    } else if (common[i + 1][j] >= common[i][j + 1]) {
      left.push({ text: a[i++], changed: true });
    } else {
      right.push({ text: b[j++], changed: true });
    }
  }
  for (; i < a.length; i++) left.push({ text: a[i], changed: true });
  for (; j < b.length; j++) right.push({ text: b[j], changed: true });
  return { before: joined(left), after: joined(right) };
}
