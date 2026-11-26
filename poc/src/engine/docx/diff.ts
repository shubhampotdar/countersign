/**
 * Document diff: align paragraphs (exact text first, then by word similarity),
 * then a word-level diff inside paragraphs that changed. Output is what a
 * redline view needs: per block, equal/inserted/deleted word segments.
 */
import { diffArrays } from 'diff';
import { alignSequences, bagSimilarity, type AlignPair } from '../common/align';
import type { DocBlock, DocModel } from './parse';

export interface Segment { op: 'eq' | 'ins' | 'del'; text: string }

export interface BlockDiff {
  status: 'same' | 'modified' | 'inserted' | 'deleted';
  oldIndex: number | null;
  newIndex: number | null;
  /** word-level segments for modified blocks; whole text for inserted/deleted */
  segments: Segment[];
  styleChanged?: boolean;
  /** nearest heading above (for "Section 4 · Rent" style labels) */
  section?: string;
}

export interface DocDiff {
  blocks: BlockDiff[];
  counts: { modified: number; inserted: number; deleted: number; wordsAdded: number; wordsRemoved: number };
  summary: string;
}

export const normText = (s: string) => s.replace(/\s+/g, ' ').trim();
export const words = (s: string) => normText(s).toLowerCase().split(/[^\p{L}\p{N}$%.,]+/u).filter(Boolean);
const blockSig = (b: DocBlock) => `${b.kind}|${b.style ?? ''}|${normText(b.text)}`;

export function alignBlocks(a: DocModel, b: DocModel): AlignPair[] {
  const wa = a.blocks.map((x) => words(x.text)), wb = b.blocks.map((x) => words(x.text));
  return alignSequences(a.blocks.map(blockSig), b.blocks.map(blockSig), {
    similarity: (i, j) => (a.blocks[i].kind !== b.blocks[j].kind ? 0 : bagSimilarity(wa[i], wb[j])),
    threshold: 0.45,
    equalGapThreshold: 0.2,
  });
}

/**
 * Word-level redline. Tokens are whole whitespace-delimited words (punctuation
 * stays attached), so “(3%)” -> “(3.5%)” reads as one replaced word, the way a
 * lawyer would mark it up, rather than an inserted “.5”.
 */
export function wordSegments(before: string, after: string): Segment[] {
  const tok = (s: string) => s.split(/(\s+)/).filter((t) => t !== '');
  const parts = diffArrays(tok(before), tok(after));
  const out: Segment[] = [];
  for (const p of parts) {
    const op: Segment['op'] = p.added ? 'ins' : p.removed ? 'del' : 'eq';
    const text = p.value.join('');
    const last = out[out.length - 1];
    if (last && last.op === op) last.text += text;
    else out.push({ op, text });
  }
  // show deletions before insertions within a replaced run
  for (let i = 0; i + 1 < out.length; i++) {
    if (out[i].op === 'ins' && out[i + 1].op === 'del') [out[i], out[i + 1]] = [out[i + 1], out[i]];
  }
  return out;
}

const countWords = (s: string) => (normText(s) ? normText(s).split(' ').length : 0);

export function sectionLabels(m: DocModel): (string | undefined)[] {
  let cur: string | undefined;
  return m.blocks.map((b) => {
    if (b.level !== undefined && b.level > 0) cur = normText(b.text).slice(0, 60);
    return cur;
  });
}

export function diffDocs(a: DocModel, b: DocModel): DocDiff {
  const pairs = alignBlocks(a, b);
  const secA = sectionLabels(a), secB = sectionLabels(b);
  const counts = { modified: 0, inserted: 0, deleted: 0, wordsAdded: 0, wordsRemoved: 0 };
  const blocks: BlockDiff[] = pairs.map((p) => {
    if (p.a === null) {
      const t = b.blocks[p.b!].text;
      if (normText(t)) { counts.inserted++; counts.wordsAdded += countWords(t); }
      return { status: 'inserted', oldIndex: null, newIndex: p.b, segments: [{ op: 'ins', text: t }], section: secB[p.b!] };
    }
    if (p.b === null) {
      const t = a.blocks[p.a].text;
      if (normText(t)) { counts.deleted++; counts.wordsRemoved += countWords(t); }
      return { status: 'deleted', oldIndex: p.a, newIndex: null, segments: [{ op: 'del', text: t }], section: secA[p.a] };
    }
    const x = a.blocks[p.a], y = b.blocks[p.b];
    const styleChanged = (x.style ?? '') !== (y.style ?? '');
    if (x.text === y.text && !styleChanged) return { status: 'same', oldIndex: p.a, newIndex: p.b, segments: [{ op: 'eq', text: y.text }], section: secB[p.b] };
    counts.modified++;
    const segments = wordSegments(x.text, y.text);
    for (const s of segments) {
      if (s.op === 'ins') counts.wordsAdded += countWords(s.text);
      if (s.op === 'del') counts.wordsRemoved += countWords(s.text);
    }
    return { status: 'modified', oldIndex: p.a, newIndex: p.b, segments, styleChanged: styleChanged || undefined, section: secB[p.b] };
  });
  return { blocks, counts, summary: summarizeDoc(counts) };
}

const plural = (n: number, w: string) => `${n} ${w}${n === 1 ? '' : 's'}`;

export function summarizeDoc(c: DocDiff['counts']): string {
  const parts: string[] = [];
  if (c.modified) parts.push(`${plural(c.modified, 'paragraph')} changed`);
  if (c.inserted) parts.push(`${c.inserted} added`);
  if (c.deleted) parts.push(`${c.deleted} removed`);
  if (!parts.length) return 'No changes';
  return `${parts.join(', ')} (+${c.wordsAdded} / −${c.wordsRemoved} words)`;
}
