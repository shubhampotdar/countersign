/**
 * Paragraph-level three-way merge of documents.
 *  - a paragraph changed on one side only: take that side;
 *  - changed on both sides differently: conflict (keep Main / use draft /
 *    revert / type the final wording);
 *  - deleted on one side and edited on the other: conflict (delete / keep);
 *  - paragraphs inserted by both sides at the same place: both kept (Main's
 *    first), identical insertions collapse.
 *
 * The work grows with the paragraphs, never with their square: both
 * alignments and every word diff draw on one budget (docx/diff.ts DocWork),
 * and `notices` says what was simplified past it.
 */
import { bookmarkClashes } from './bookmarks';
import type { AlignPair } from '../common/align';
import { ConflictLog, typedText } from '../common/conflicts';
import type { ConflictVersion, MergeConflict, Resolutions } from '../types';
import { alignBlocks, DocWork, normText, sectionLabels, wordSegments } from './diff';
import type { DocBlock, DocModel } from './parse';
import { mergeHeadersFooters, mergeNotes, type DocPartItem, type NoteChoice } from './items';

export interface DocOrigin {
  side: 'main' | 'branch' | 'base';
  index: number;
  /** replacement text typed while resolving a conflict */
  customText?: string;
  /**
   * Main's table, with these of its cells (row and column among its visible
   * ones) taken from the draft's table `index`: both sides reworded the
   * table, in different cells
   */
  draftCells?: { index: number; cells: Array<[number, number]> };
}

export interface DocMergeResult {
  origins: DocOrigin[];
  /** where the merged headers, footers and notes come from, for the writer */
  items: DocItemPlan;
  model: DocModel;
  conflicts: MergeConflict[];
  unresolved: MergeConflict[];
  stats: { fromMain: number; fromBranch: number; both: number; inserted: number; deleted: number };
  /**
   * What the merge simplified because the work it would take was over budget,
   * one plain sentence each; absent when nothing was.
   */
  notices?: string[];
  /** formatting one side changed that the merged document does not hold, a sentence each */
  lost?: string[];
}

type Side = 'main' | 'branch';

/** Where each merged header, footer and note comes from. */
export interface DocItemPlan {
  headersFooters: Array<DocPartItem & { side: 'main' | 'branch' | 'base' }>;
  /** whether the merged headers and footers are not Main's own */
  headersFootersChanged: boolean;
  /** for each merged block, the notes its references a reader sees point at, in order */
  notes: NoteChoice[][];
  /** for each merged block (by index), the bookmark names (lower case) the writer leaves out of it (bookmarks.ts) */
  bookmarksDropped?: Map<number, Set<string>>;
}

/** How many notes each block of a version holds. */
function counts(model: DocModel): Map<number, number> {
  const out = new Map<number, number>();
  for (const note of model.notes ?? []) out.set(note.block, (out.get(note.block) ?? 0) + 1);
  return out;
}

interface MergedBlock {
  side: DocOrigin['side'];
  index: number;
  none: boolean;
  counterparts: { base?: number; main?: number; branch?: number };
}

/** Headers, footers and notes merged three ways, each merged block's notes with it. */
function mergeItems(
  base: DocModel,
  main: DocModel,
  branch: DocModel,
  origins: DocOrigin[],
  layouts: { main: SideLayout; branch: SideLayout },
  log: ConflictLog,
) {
  const headersFooters = mergeHeadersFooters(
    { base: base.headersFooters, main: main.headersFooters, branch: branch.headersFooters },
    log,
  );
  if (!base.notes && !main.notes && !branch.notes)
    return { headersFooters, notes: { notes: [], items: [] } };
  // each side's paragraph -> the starting point's
  const toBase = { main: new Map<number, number>(), branch: new Map<number, number>() };
  for (const side of ['main', 'branch'] as const)
    layouts[side].indexOf.forEach((index, at) => {
      if (index >= 0) toBase[side].set(index, at);
    });
  const merged = origins.map((origin): MergedBlock => {
    const at = origin.side === 'base' ? origin.index : toBase[origin.side].get(origin.index);
    const counterpart = (side: 'main' | 'branch'): number | undefined => {
      if (origin.side === side) return origin.index;
      const index = at === undefined ? -1 : layouts[side].indexOf[at];
      return index >= 0 ? index : undefined;
    };
    return {
      side: origin.side,
      index: origin.index,
      // a paragraph with typed wording has no notes
      none: origin.customText !== undefined,
      counterparts: { base: at, main: counterpart('main'), branch: counterpart('branch') },
    };
  });
  // a paragraph whose wording both sides kept, and whose notes only one side added or removed: that side's
  const sources = { base, main, branch };
  const noteCounts = { base: counts(base), main: counts(main), branch: counts(branch) };
  merged.forEach((block, i) => {
    if (block.none || block.side === 'base' || block.counterparts.base === undefined) return;
    const other = block.side === 'main' ? 'branch' : 'main';
    const there = block.counterparts[other];
    if (there === undefined) return;
    const was = noteCounts.base.get(block.counterparts.base) ?? 0;
    const own = noteCounts[block.side].get(block.index) ?? 0;
    const theirs = noteCounts[other].get(there) ?? 0;
    if (own !== was || theirs === was) return;
    if (
      signature(sources[other].blocks[there]) !== signature(sources[block.side].blocks[block.index])
    )
      return;
    origins[i] = { side: other, index: there };
    block.side = other;
    block.index = there;
  });
  return {
    headersFooters,
    notes: mergeNotes({ base: base.notes, main: main.notes, branch: branch.notes }, merged, log),
  };
}

/** Each block's notes, as kind and text in order, by block. */
function notesByBlock(model: DocModel): Map<number, string[]> {
  const out = new Map<number, string[]>();
  for (const note of model.notes ?? []) {
    const list = out.get(note.block) ?? [];
    list.push(`${note.kind}\u0000${note.text}`);
    out.set(note.block, list);
  }
  return out;
}

/** Whether two lists of a paragraph's notes pair one to one (same count, same kinds). */
const notesPair = (a: string[], b: string[]): boolean =>
  a.length === b.length &&
  a.every((note, k) => note.split('\u0000')[0] === b[k].split('\u0000')[0]);

/** What makes two paragraphs the same: kind, style and wording (whitespace aside). */
export function signature(block: DocBlock | undefined): string {
  return block ? `${block.kind}|${block.style ?? ''}|${normText(block.text)}` : '∅';
}

/** Whether a paragraph is as another reads and looks: its signature and its formatting. */
const same = (a: DocBlock | undefined, b: DocBlock | undefined): boolean =>
  signature(a) === signature(b) && a?.shape === b?.shape;

/** A paragraph as a person finds it in a sentence. */
const quoted = (block: DocBlock | undefined): string => {
  const text = normText(block?.text ?? '');
  return text ? `“${text.length > 60 ? `${text.slice(0, 57)}…` : text}”` : 'an empty paragraph';
};

/** One side's paragraphs seen from the starting point. */
export interface SideLayout {
  /** base index -> this side's index (-1 when this side deleted the paragraph) */
  indexOf: number[];
  /** base index of the paragraph after the gap -> paragraphs this side inserted there, in order */
  insertedBefore: Map<number, number[]>;
}

/** A paragraph's words, lower-cased and without punctuation, for placing a rewritten one. */
function wordsOf(block: DocBlock): Set<string> {
  return new Set(
    normText(block.text)
      .toLowerCase()
      .match(/[\p{L}\p{N}]+/gu) ?? [],
  );
}

/** How much of two paragraphs' words they share (0 to 1). */
function overlap(a: Set<string>, b: Set<string>): number {
  if (!a.size || !b.size) return 0;
  let shared = 0;
  for (const word of a) if (b.has(word)) shared++;
  return shared / Math.max(a.size, b.size);
}

/** Below this share of words, a new paragraph is not taken for a rewrite of a deleted one. */
const PLACE_OVERLAP = 0.34;

/**
 * Where a side's new paragraphs sit among the paragraphs it deleted at the
 * same place. The alignment lists a run of deletions, then the run of
 * insertions that replaced them; a paragraph the other side keeps from that
 * run (it edited it) would then land before every new one. Each new
 * paragraph goes right after the deleted paragraph it most resembles
 * (keeping the side's order), so a kept paragraph lands where the side's
 * rewrite of its neighbour puts it; a new paragraph like none goes with the
 * next one that is like one, or at the end.
 */
function placed(pairs: AlignPair[], base: DocModel, side: DocModel): AlignPair[] {
  const out: AlignPair[] = [];
  let i = 0;
  while (i < pairs.length) {
    let j = i;
    while (j < pairs.length && pairs[j].kind === 'deleted') j++;
    let k = j;
    while (k < pairs.length && pairs[k].kind === 'inserted') k++;
    if (j === i || k === j) {
      for (const item of pairs.slice(i, Math.max(k, i + 1))) out.push(item);
      i = Math.max(k, i + 1);
      continue;
    }
    const deleted = pairs.slice(i, j);
    const inserted = pairs.slice(j, k);
    const after = new Map<number, AlignPair[]>();
    // new paragraphs like none of the deleted ones wait for the next that is like one, and go with it
    let waiting: AlignPair[] = [];
    let from = 0;
    for (const pair of inserted) {
      const words = wordsOf(side.blocks[pair.b as number]);
      let best = -1;
      let bestOverlap = PLACE_OVERLAP;
      for (let d = from; d < deleted.length; d++) {
        const share = overlap(words, wordsOf(base.blocks[deleted[d].a as number]));
        if (share >= bestOverlap && (best < 0 || share > bestOverlap)) {
          best = d;
          bestOverlap = share;
        }
      }
      if (best < 0) waiting.push(pair);
      else {
        const atBest = after.get(best);
        if (atBest) {
          for (const one of waiting) atBest.push(one);
          atBest.push(pair);
        } else after.set(best, [...waiting, pair]);
        waiting = [];
        from = best;
      }
    }
    const rest = waiting;
    deleted.forEach((pair, d) => out.push(pair, ...(after.get(d) ?? [])));
    for (const item of rest) out.push(item);
    i = k;
  }
  return out;
}

export function sideLayout(pairs: AlignPair[], baseLength: number): SideLayout {
  const indexOf = Array.from({ length: baseLength }, () => -1);
  const insertedBefore = new Map<number, number[]>();
  let next = baseLength;
  // from the end, so each insertion knows the base paragraph after it; each list is reversed once at the end
  for (let i = pairs.length - 1; i >= 0; i--) {
    const pair = pairs[i];
    if (pair.a !== null) {
      next = pair.a;
      if (pair.b !== null) indexOf[pair.a] = pair.b;
    } else {
      const list = insertedBefore.get(next);
      if (list) list.push(pair.b);
      else insertedBefore.set(next, [pair.b]);
    }
  }
  for (const list of insertedBefore.values()) list.reverse();
  return { indexOf, insertedBefore };
}

/**
 * The draft's insertions at one place that are the same paragraph as one of
 * Main's there: each of Main's, in order, takes the first of the draft's with
 * its signature not taken yet. By signature, so it costs the insertions, not
 * every pair of them.
 */
function twinsOf(
  main: DocModel,
  branch: DocModel,
  mainInserted: number[],
  branchInserted: number[],
): Set<number> {
  const twins = new Set<number>();
  if (!mainInserted.length || !branchInserted.length) return twins;
  const bySignature = new Map<string, { indices: number[]; next: number }>();
  for (const branchIndex of branchInserted) {
    const key = signature(branch.blocks[branchIndex]);
    const entry = bySignature.get(key);
    if (entry) entry.indices.push(branchIndex);
    else bySignature.set(key, { indices: [branchIndex], next: 0 });
  }
  for (const mainIndex of mainInserted) {
    const entry = bySignature.get(signature(main.blocks[mainIndex]));
    if (entry && entry.next < entry.indices.length) twins.add(entry.indices[entry.next++]);
  }
  return twins;
}

/** A side's paragraph in a conflict: its text and its word changes against the starting point. */
function editedVersion(base: DocBlock, edited: DocBlock, work: DocWork): ConflictVersion {
  return {
    exists: true,
    text: normText(edited.text),
    detail: JSON.stringify(wordSegments(base.text, edited.text, work)),
  };
}

const DELETED_VERSION: ConflictVersion = { exists: false, text: 'Paragraph deleted' };

function deleteEditConflict(
  index: number,
  section: string,
  base: DocBlock,
  main: DocBlock | undefined,
  branch: DocBlock | undefined,
  deletedBy: Side,
  work: DocWork,
  notesOnly = false,
): MergeConflict {
  const deleter = deletedBy === 'main' ? 'Main' : 'This draft';
  const editor = deletedBy === 'main' ? 'this draft' : 'Main';
  const edited = notesOnly ? 'edited its footnotes or endnotes' : 'edited it';
  const owner = deletedBy === 'main' ? 'the draft' : 'Main';
  return {
    id: `paradel|${index}`,
    kind: 'paragraph-delete-edit',
    sheet: 'Document',
    location: `Paragraph ${index + 1} (at the starting point)`,
    label: section,
    description: `${deleter} deleted this paragraph, but ${editor} ${edited}.`,
    base: { exists: true, text: normText(base.text) },
    main: main ? editedVersion(base, main, work) : { ...DELETED_VERSION },
    branch: branch ? editedVersion(base, branch, work) : { ...DELETED_VERSION },
    options: [
      { key: 'delete', label: 'Delete the paragraph' },
      { key: 'keep', label: `Keep it with ${owner}’s edits` },
    ],
    allowCustom: false,
  };
}

/**
 * The cells to take from the draft when both sides reworded a table in
 * different cells: the three tables of one grid and one formatting (only
 * words changed), and no cell reworded by both, differently. Null when the
 * table must be merged as one unit.
 */
/** A table's shape: how many cells each row has. */
const grid = (rows: string[][]): string => rows.map((row) => row.length).join(',');

function cellByCell(
  base: DocBlock | undefined,
  main: DocBlock | undefined,
  branch: DocBlock | undefined,
): Array<[number, number]> | null {
  if (base?.kind !== 'table' || main?.kind !== 'table' || branch?.kind !== 'table') return null;
  if (!base.rows || !main.rows || !branch.rows) return null;
  if (main.shape !== base.shape || branch.shape !== base.shape) return null;
  if (grid(main.rows) !== grid(base.rows) || grid(branch.rows) !== grid(base.rows)) return null;
  const fromDraft: Array<[number, number]> = [];
  for (const [r, row] of base.rows.entries())
    for (const [c, was] of row.entries()) {
      const ours = normText(main.rows[r][c]);
      const theirs = normText(branch.rows[r][c]);
      if (theirs === normText(was) || theirs === ours) continue;
      if (ours !== normText(was)) return null;
      fromDraft.push([r, c]);
    }
  return fromDraft.length ? fromDraft : null;
}

const blockTexts = (model: DocModel, indices: number[]): string =>
  indices.map((index) => normText(model.blocks[index].text)).join('\n');

/** Both sides replaced the paragraphs `[from, to)` of the starting point (each deleted by one side or both), differently. */
function replaceReplaceConflict(
  from: number,
  to: number,
  sections: (string | undefined)[],
  base: DocModel,
  main: DocModel,
  branch: DocModel,
  mainInserted: number[],
  branchInserted: number[],
): MergeConflict {
  const baseIndices = Array.from({ length: to - from }, (_, i) => from + i);
  const where = to - from === 1 ? `Paragraph ${from + 1}` : `Paragraphs ${from + 1}–${to}`;
  return {
    id: `parareplace|${from}|${to}`,
    kind: 'paragraph-replace',
    sheet: 'Document',
    location: `${where} (at the starting point)`,
    label: sections[from] ? `${sections[from]}` : where,
    description:
      'Both Main and this draft replaced this text, differently. Only one version can stay.',
    base: { exists: true, text: blockTexts(base, baseIndices) },
    main: { exists: mainInserted.length > 0, text: blockTexts(main, mainInserted) },
    branch: { exists: branchInserted.length > 0, text: blockTexts(branch, branchInserted) },
    options: [
      {
        key: 'main',
        label: 'Keep Main’s version',
        lines: mainInserted.map((index) => normText(main.blocks[index].text)),
      },
      {
        key: 'branch',
        label: 'Use the draft’s version',
        lines: branchInserted.map((index) => normText(branch.blocks[index].text)),
      },
    ],
    allowCustom: false,
  };
}

/** The text of a paragraph's text boxes, quoted. */
const boxes = (block: DocBlock): string => `“${normText(block.boxText ?? '')}”`;

function editEditConflict(
  index: number,
  mainIndex: number,
  section: string,
  base: DocBlock,
  main: DocBlock,
  branch: DocBlock,
  work: DocWork,
  /** what else differs, which keeps one version whole: its notes, or the text of its text boxes */
  whole: false | 'notes' | 'boxes' = false,
): MergeConflict {
  return {
    id: `para|${index}`,
    kind: 'paragraph',
    sheet: 'Document',
    location: `Paragraph ${mainIndex + 1}`,
    label: section,
    description:
      whole === 'boxes'
        ? `Both Main and this draft changed this paragraph differently: the text in its text box too (starting point ${boxes(base)}, Main ${boxes(main)}, the draft ${boxes(branch)}), so one version is kept whole.`
        : whole
          ? 'Both Main and this draft changed this paragraph differently: its footnotes or endnotes too, so one version is kept whole.'
          : 'Both Main and this draft changed this paragraph differently.',
    base: { exists: true, text: base.text },
    main: {
      exists: true,
      text: main.text,
      detail: JSON.stringify(wordSegments(base.text, main.text, work)),
    },
    branch: {
      exists: true,
      text: branch.text,
      detail: JSON.stringify(wordSegments(base.text, branch.text, work)),
    },
    options: [
      { key: 'main', label: 'Keep Main' },
      { key: 'branch', label: 'Use the draft' },
      { key: 'base', label: 'Revert to the starting point' },
    ],
    allowCustom: true,
  };
}

/**
 * Where both sides replaced paragraphs in one place: from `start`, the run
 * of paragraphs either side deleted, when one in it was deleted by both or
 * one side's new paragraphs sit inside the other's deleted run, and both
 * brought new paragraphs of their own. Both versions cannot be kept.
 */
function replacedRegion(
  main: DocModel,
  branch: DocModel,
  mainLayout: SideLayout,
  branchLayout: SideLayout,
  start: number,
): { end: number; mainInserted: number[]; branchInserted: number[] } | null {
  const baseLength = mainLayout.indexOf.length;
  let end = start;
  while (end < baseLength && (mainLayout.indexOf[end] < 0 || branchLayout.indexOf[end] < 0)) end++;
  if (end === start) return null;
  const gaps = Array.from({ length: end - start + 1 }, (_, i) => start + i);
  const deletedBy = (side: SideLayout, index: number) =>
    index >= start && index < end && side.indexOf[index] < 0;
  // a side's new paragraphs at a gap strictly inside the other's deleted run
  const inside = (side: SideLayout, other: SideLayout) =>
    gaps.some(
      (gap) => side.insertedBefore.has(gap) && deletedBy(other, gap - 1) && deletedBy(other, gap),
    );
  const touched =
    gaps.some((index) => deletedBy(mainLayout, index) && deletedBy(branchLayout, index)) ||
    inside(mainLayout, branchLayout) ||
    inside(branchLayout, mainLayout);
  if (!touched) return null;
  const mainInserted = gaps.flatMap((at) => mainLayout.insertedBefore.get(at) ?? []);
  const branchInserted = gaps.flatMap((at) => branchLayout.insertedBefore.get(at) ?? []);
  const twins = twinsOf(main, branch, mainInserted, branchInserted);
  const branchOwn = branchInserted.filter((index) => !twins.has(index)).length;
  const mainOwn = mainInserted.length - (branchInserted.length - branchOwn);
  return mainOwn > 0 && branchOwn > 0 ? { end, mainInserted, branchInserted } : null;
}

export function mergeDocs(
  base: DocModel,
  main: DocModel,
  branch: DocModel,
  resolutions: Resolutions = {},
): DocMergeResult {
  const log = new ConflictLog(resolutions);
  const work = new DocWork();
  const baseLength = base.blocks.length;
  const mainLayout = sideLayout(placed(alignBlocks(base, main, work), base, main), baseLength);
  const branchLayout = sideLayout(
    placed(alignBlocks(base, branch, work), base, branch),
    baseLength,
  );
  const sections = sectionLabels(base);
  // a paragraph's notes are part of it: an edit to them is an edit of the paragraph
  const notes = {
    base: notesByBlock(base),
    main: notesByBlock(main),
    branch: notesByBlock(branch),
  };
  const notesAt = (version: 'base' | Side, index: number): string[] =>
    notes[version].get(index) ?? [];
  const notesChanged = (side: Side, index: number, at: number): boolean =>
    notesAt(side, index).join('\u0001') !== notesAt('base', at).join('\u0001');
  const stats = { fromMain: 0, fromBranch: 0, both: 0, inserted: 0, deleted: 0 };
  const lost: string[] = [];
  const origins: DocOrigin[] = [];

  for (let start = 0; start <= baseLength; start++) {
    const region = replacedRegion(main, branch, mainLayout, branchLayout, start);
    let gap = start;
    if (region) {
      // both replaced the same paragraphs, differently: one side's version of them, never both
      const conflict = replaceReplaceConflict(
        start,
        region.end,
        sections,
        base,
        main,
        branch,
        region.mainInserted,
        region.branchInserted,
      );
      const winner: Side = log.decide(conflict, 'main') === 'branch' ? 'branch' : 'main';
      const layout = winner === 'main' ? mainLayout : branchLayout;
      for (let at = start; at <= region.end; at++) {
        for (const index of layout.insertedBefore.get(at) ?? []) {
          origins.push({ side: winner, index });
          stats.inserted++;
        }
        if (at === region.end) break;
        if (layout.indexOf[at] < 0) stats.deleted++;
        else origins.push({ side: winner, index: layout.indexOf[at] });
      }
      gap = region.end;
    } else {
      // paragraphs both sides deleted from here on, and the gaps around them: one region
      while (gap < baseLength && mainLayout.indexOf[gap] < 0 && branchLayout.indexOf[gap] < 0)
        gap++;
      const gaps = Array.from({ length: gap - start + 1 }, (_, i) => start + i);
      const mainInserted = gaps.flatMap((at) => mainLayout.insertedBefore.get(at) ?? []);
      const branchInserted = gaps.flatMap((at) => branchLayout.insertedBefore.get(at) ?? []);
      stats.deleted += gap - start;
      // paragraphs inserted here (both sides' own: replacements are regions above): Main's
      // first, the draft's after; one inserted by both appears once
      const twins = twinsOf(main, branch, mainInserted, branchInserted);
      for (const mainIndex of mainInserted) {
        origins.push({ side: 'main', index: mainIndex });
        stats.inserted++;
      }
      for (const branchIndex of branchInserted) {
        if (twins.has(branchIndex)) continue;
        origins.push({ side: 'branch', index: branchIndex });
        stats.inserted++;
      }
    }
    start = gap;
    if (gap === baseLength) break;

    const baseBlock = base.blocks[gap];
    const mainIndex = mainLayout.indexOf[gap];
    const branchIndex = branchLayout.indexOf[gap];
    const mainBlock = mainIndex >= 0 ? main.blocks[mainIndex] : undefined;
    const branchBlock = branchIndex >= 0 ? branch.blocks[branchIndex] : undefined;
    const section = sections[gap] ? `${sections[gap]}` : `Paragraph ${gap + 1}`;
    if (!mainBlock || !branchBlock) {
      // deleted on one side: gone, unless the other side edited it
      const deletedBy: Side = mainBlock ? 'branch' : 'main';
      const kept = mainBlock ?? branchBlock;
      const keeper: Side = deletedBy === 'main' ? 'branch' : 'main';
      const keptNotes = notesChanged(keeper, keeper === 'main' ? mainIndex : branchIndex, gap);
      const reworded = signature(kept) !== signature(baseBlock);
      if (!reworded && !keptNotes) {
        stats.deleted++;
        continue;
      }
      const conflict = deleteEditConflict(
        gap,
        section,
        baseBlock,
        mainBlock,
        branchBlock,
        deletedBy,
        work,
        !reworded,
      );
      if (log.decide(conflict, 'delete') !== 'keep') {
        stats.deleted++;
        continue;
      }
      origins.push(
        mainBlock ? { side: 'main', index: mainIndex } : { side: 'branch', index: branchIndex },
      );
      continue;
    }
    const mainUnchanged = same(mainBlock, baseBlock);
    const branchUnchanged = same(branchBlock, baseBlock);
    const mainReworded = signature(mainBlock) !== signature(baseBlock);
    const branchReworded = signature(branchBlock) !== signature(baseBlock);
    // both changed the paragraph's notes in ways that do not pair note by note
    // (one removed a note the other edited): one version of the paragraph, whole
    const noteClash =
      notesChanged('main', mainIndex, gap) &&
      notesChanged('branch', branchIndex, gap) &&
      notesAt('main', mainIndex).join('\u0001') !== notesAt('branch', branchIndex).join('\u0001') &&
      !(
        notesPair(notesAt('main', mainIndex), notesAt('base', gap)) &&
        notesPair(notesAt('branch', branchIndex), notesAt('base', gap))
      );
    // both changed it, and one its text box's text, which goes with the paragraph whole: one
    // version, never a silent winner (eleventh review, should 4)
    const boxChanged = (block: DocBlock | undefined): boolean =>
      (block?.boxText ?? '') !== (baseBlock?.boxText ?? '');
    const boxClash =
      (boxChanged(mainBlock) || boxChanged(branchBlock)) &&
      !mainUnchanged &&
      !branchUnchanged &&
      !same(mainBlock, branchBlock);
    if (noteClash || boxClash) {
      const conflict = editEditConflict(
        gap,
        mainIndex,
        section,
        baseBlock,
        mainBlock,
        branchBlock,
        work,
        noteClash ? 'notes' : 'boxes',
      );
      const choice = log.decide(conflict, 'main');
      const typed = typedText(choice);
      if (typed !== undefined) origins.push({ side: 'main', index: mainIndex, customText: typed });
      else if (choice === 'branch') origins.push({ side: 'branch', index: branchIndex });
      else if (choice === 'base') origins.push({ side: 'base', index: gap });
      else origins.push({ side: 'main', index: mainIndex });
      continue;
    }
    if (mainUnchanged && branchUnchanged) {
      origins.push({ side: 'main', index: mainIndex });
      continue;
    }
    if (mainUnchanged) {
      origins.push({ side: 'branch', index: branchIndex });
      stats.fromBranch++;
      continue;
    }
    if (branchUnchanged) {
      origins.push({ side: 'main', index: mainIndex });
      stats.fromMain++;
      continue;
    }
    if (signature(mainBlock) === signature(branchBlock)) {
      origins.push({ side: 'main', index: mainIndex });
      stats.both++;
      if (mainBlock?.shape !== branchBlock?.shape)
        lost.push(
          `The draft’s formatting of the paragraph ${quoted(branchBlock)}, which Main also reformatted: Main’s is kept.`,
        );
      continue;
    }
    // one side reworded it, the other only reformatted it: the wording wins, the formatting is named
    if (!mainReworded || !branchReworded) {
      const reworded: Side = mainReworded ? 'main' : 'branch';
      origins.push(
        reworded === 'main'
          ? { side: 'main', index: mainIndex }
          : { side: 'branch', index: branchIndex },
      );
      if (reworded === 'main') stats.fromMain++;
      else stats.fromBranch++;
      lost.push(
        reworded === 'main'
          ? `The draft’s formatting of the paragraph ${quoted(branchBlock)}, which Main reworded: Main’s is kept.`
          : `Main’s formatting of the paragraph ${quoted(mainBlock)}, which the draft reworded: the draft’s is kept.`,
      );
      continue;
    }
    // a table both sides reworded in different cells: Main's, with the draft's cells
    const fromDraft =
      notesAt('main', mainIndex).length || notesAt('branch', branchIndex).length
        ? null
        : cellByCell(baseBlock, mainBlock, branchBlock);
    if (fromDraft) {
      origins.push({
        side: 'main',
        index: mainIndex,
        draftCells: { index: branchIndex, cells: fromDraft },
      });
      stats.both++;
      continue;
    }
    const conflict = editEditConflict(
      gap,
      mainIndex,
      section,
      baseBlock,
      mainBlock,
      branchBlock,
      work,
    );
    const choice = log.decide(conflict, 'main');
    const typed = typedText(choice);
    if (choice === 'branch') origins.push({ side: 'branch', index: branchIndex });
    else if (choice === 'base') origins.push({ side: 'base', index: gap });
    else if (typed !== undefined)
      origins.push({ side: 'main', index: mainIndex, customText: typed });
    else origins.push({ side: 'main', index: mainIndex });
  }

  const sources = { main, branch, base };
  const blockAt = (origin: DocOrigin, index: number): DocBlock => {
    const source = sources[origin.side].blocks[origin.index];
    const taken = origin.draftCells;
    if (taken && source.rows) {
      const draft = branch.blocks[taken.index].rows ?? [];
      const rows = source.rows.map((row) => [...row]);
      for (const [r, c] of taken.cells) rows[r][c] = draft[r][c];
      return { ...source, index, rows, text: rows.map((row) => row.join(' | ')).join('\n') };
    }
    return {
      ...source,
      index,
      text: origin.customText ?? source.text,
      runs: origin.customText !== undefined ? [{ text: origin.customText }] : source.runs,
    };
  };
  const items = mergeItems(
    base,
    main,
    branch,
    origins,
    { main: mainLayout, branch: branchLayout },
    log,
  );
  // a bookmark name both sides hold, in different paragraphs: one side's stays
  const bookmarksDropped = bookmarkClashes(origins, { base, main, branch }, log);
  const model: DocModel = { blocks: origins.map(blockAt) };
  if (items.headersFooters.length)
    model.headersFooters = items.headersFooters.map(({ side: _, ...item }) => item);
  if (items.notes.items.length) model.notes = items.notes.items;
  const result: DocMergeResult = {
    origins,
    model,
    items: {
      headersFooters: items.headersFooters,
      headersFootersChanged:
        items.headersFooters.some((item) => item.side !== 'main') ||
        items.headersFooters.length !== (main.headersFooters?.length ?? 0),
      notes: items.notes.notes,
      ...(bookmarksDropped.size ? { bookmarksDropped } : {}),
    },
    conflicts: log.conflicts,
    unresolved: log.unresolved(),
    stats,
  };
  const notices = [
    ...new Set([
      ...(base.notices ?? []),
      ...(main.notices ?? []),
      ...(branch.notices ?? []),
      ...work.notices('merge'),
    ]),
  ];
  if (notices.length) result.notices = notices;
  if (lost.length) result.lost = lost;
  return result;
}
