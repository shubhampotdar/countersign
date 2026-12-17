/**
 * Self-check for document merges (see xlsx/selfcheck.ts): re-diff the written
 * document against each side; every paragraph either side changed must be in
 * the result, and every difference must be explained by the other side's
 * changes or by a recorded decision.
 */
import { typedText } from '../common/conflicts';
import { faultResidue } from '../common/written-faults';
import { must } from '../common/must';
import type { MergeConflict, SelfCheckResult } from '../types';
import { alignBlocks, diffDocs, normText, type BlockDiff } from './diff';
import { sideLayout, signature, type SideLayout } from './merge';
import type { DocBlock, DocModel } from './parse';
import { keyedNotes, noteLabel } from './items';
import { movesAlike, paragraphMoves, type ParagraphMove } from './moves';
import { combineWords } from './word-merge';

/** Messages quote at most this many characters of a paragraph. */
const QUOTE_LENGTH = 70;

/**
 * A paragraph the diff calls changed for its formatting alone (BlockDiff.formatChanged):
 * the check here is of wording, and the writer renumbers what a paragraph points at (a
 * list, a picture, a comment), so it reads as the paragraph unchanged, as it did before
 * the diff counted formatting (review 9, item 12).
 */
const onlyReformatted = (block: BlockDiff): boolean =>
  block.status === 'modified' &&
  block.formatChanged === true &&
  !block.styleChanged &&
  block.segments.every((segment) => segment.op === 'eq');

function quote(text: string): string {
  return text.length > QUOTE_LENGTH ? `${text.slice(0, QUOTE_LENGTH)}…` : text;
}

/** Whether tables have one grid: as many rows, and as many cells in each. */
function oneGrid(...tables: Array<DocBlock | undefined>): boolean {
  const grids = tables.map((table) => table?.rows?.map((row) => row.length).join(','));
  return grids.every((grid) => grid !== undefined && grid === grids[0]);
}

/** Whether each cell of a table that changed from `was` to `now` reads the same in `merged` (a table merged cell by cell). */
function cellsCarried(was?: DocBlock, now?: DocBlock, merged?: DocBlock): boolean {
  if (!oneGrid(was, now, merged)) return false;
  const [before, after, result] = [was, now, merged].map((table) => must(table?.rows, 'rows'));
  return after.every((row, r) =>
    row.every((cell, c) => {
      const text = normText(cell);
      return text === normText(before[r][c]) || text === normText(result[r][c]);
    }),
  );
}

/** Whether each cell where the merged table differs from `other`'s is `side`'s own change from the starting point. */
function cellsExplained(
  other: DocBlock,
  merged: DocBlock,
  base: DocBlock,
  side: DocBlock,
): boolean {
  if (!oneGrid(other, merged, base, side)) return false;
  const [theirs, result, before, ours] = [other, merged, base, side].map((table) =>
    must(table.rows, 'rows'),
  );
  return result.every((row, r) =>
    row.every((cell, c) => {
      const text = normText(cell);
      if (text === normText(theirs[r][c])) return true;
      return text === normText(ours[r][c]) && text !== normText(before[r][c]);
    }),
  );
}

/** The conflicts a person decided, by the starting point's paragraph index. */
interface Decisions {
  count: number;
  /** paragraphs whose conflict was decided, whatever the choice */
  decided: Set<number>;
  /** paragraphs decided to be deleted */
  deleted: Set<number>;
  /** starting-point paragraph -> wording typed by a person, normalised */
  typed: Map<number, string>;
  /** paragraphs a side put in place of others that a person replaced with the other side's, by side */
  dropped: { main: Set<string>; branch: Set<string> };
  /**
   * starting-point paragraphs [from, to) both sides replaced (or one joined or split), the side
   * whose version a person dropped, and the wording of the version kept
   */
  replaced: Array<{ from: number; to: number; loser: 'main' | 'branch'; kept: string[] }>;
  /** wording a person chose for a paragraph one side rewrote in place: the starting point's, or typed */
  restored: Set<string>;
}

/** The side a decision for `keep` left out. */
const loserOf = (keep: 'main' | 'branch'): 'main' | 'branch' =>
  keep === 'main' ? 'branch' : 'main';

function decisionsOf(conflicts: MergeConflict[]): Decisions {
  const decisions: Decisions = {
    count: 0,
    decided: new Set(),
    deleted: new Set(),
    typed: new Map(),
    dropped: { main: new Set(), branch: new Set() },
    replaced: [],
    restored: new Set(),
  };
  for (const conflict of conflicts) {
    if (conflict.resolution === undefined) continue;
    decisions.count++;
    // document conflict ids are "<kind>|<paragraph index at the starting point>"
    const index = Number(conflict.id.split('|')[1]);
    decisions.decided.add(index);
    if (conflict.resolution === 'delete') decisions.deleted.add(index);
    const typed = typedText(conflict.resolution);
    if (typed !== undefined) decisions.typed.set(index, normText(typed));
    // a wording a person typed, or the starting point's they chose, is their decision, whatever the
    // conflict's kind (the fourteenth web look, must 3: every option offered must merge)
    if (typed !== undefined) decisions.restored.add(normText(typed));
    if (conflict.resolution === 'base' && conflict.base?.exists && conflict.base.text)
      for (const line of conflict.base.text.split('\n')) decisions.restored.add(normText(line));
    // a side's new paragraph the decision left out: a rewrite in place not chosen, a move undone,
    // a moved and edited paragraph deleted
    const id = conflict.id.split('|');
    const leftOut = (side: 'main' | 'branch') => {
      const text = conflict[side]?.text;
      if (conflict[side]?.exists && text) decisions.dropped[side].add(normText(text));
    };
    if (id[0] === 'pararewrite') {
      const rewriter = id[2] === 'branch' ? 'branch' : 'main';
      if (conflict.resolution !== rewriter) leftOut(rewriter);
      if (conflict.resolution === 'base')
        decisions.restored.add(normText(conflict.base?.text ?? ''));
      const wording = typedText(conflict.resolution);
      if (wording !== undefined) decisions.restored.add(normText(wording));
    } else if (id[0] === 'paramove')
      leftOut(loserOf(conflict.resolution === 'branch' ? 'branch' : 'main'));
    else if (id[0] === 'paramoved') {
      if (conflict.resolution !== 'main') leftOut('main');
      if (conflict.resolution !== 'branch') leftOut('branch');
      // the starting point's wording, or one typed, where the move put it
      if (conflict.resolution === 'base')
        decisions.restored.add(normText(conflict.base?.text ?? ''));
      const wording = typedText(conflict.resolution);
      if (wording !== undefined) decisions.restored.add(normText(wording));
    } else if (conflict.kind === 'paragraph-delete-edit' && conflict.resolution === 'delete') {
      leftOut('main');
      leftOut('branch');
    }
    if (conflict.kind === 'paragraph-replace') {
      const loser = conflict.resolution === 'branch' ? 'main' : 'branch';
      for (const text of (conflict[loser]?.text ?? '').split('\n'))
        decisions.dropped[loser].add(normText(text));
      // ids are "parareplace|<from>|<to>" (or "parajoin", "parasplit"): every paragraph of it decided
      const to = Number(conflict.id.split('|')[2]);
      const winner = loserOf(loser);
      const kept = conflict[winner]?.exists ? (conflict[winner]?.text ?? '').split('\n') : [];
      decisions.replaced.push({ from: index, to, loser, kept: kept.map(normText) });
      for (let at = index + 1; at < to; at++) decisions.decided.add(at);
    }
  }
  return decisions;
}

interface SideCheckInput {
  base: DocModel;
  /** the side whose changes must have arrived */
  side: DocModel;
  /** the other side, which the merged document is compared with */
  other: DocModel;
  merged: DocModel;
  /** names for messages, e.g. "The draft" and "Main" */
  sideName: string;
  otherName: string;
  /** which side `side` is */
  sideKey: 'main' | 'branch';
  /** the paragraphs each side moved (moves.ts), found here as the merge finds them */
  moves: { side: ParagraphMove[]; other: ParagraphMove[] };
  /** each side's paragraphs seen from the starting point, a swap read as the merge reads it */
  layouts: { side: SideLayout; other: SideLayout };
}

/** Strings counted with repetition: texts that may each explain one paragraph. */
class TextPool {
  private readonly counts = new Map<string, number>();

  add(text: string): void {
    this.counts.set(text, (this.counts.get(text) ?? 0) + 1);
  }

  /** Use up one copy of `text`; false when none is left. */
  take(text: string): boolean {
    const count = this.counts.get(text) ?? 0;
    if (!count) return false;
    this.counts.set(text, count - 1);
    return true;
  }
}

/**
 * What one side's changes explain about the merged document, each tied to a
 * paragraph of the starting point, so a change or a decision about one
 * paragraph never excuses a difference in another.
 */
interface SideChanges {
  /** starting-point paragraph -> the side's new wording, for paragraphs it edited */
  edited: Map<number, string>;
  /** starting-point paragraphs the side deleted */
  deleted: Set<number>;
  /** wording the merged document may contain as new paragraphs, one each */
  insertions: TextPool;
}

/**
 * The side's changes. The paragraphs it inserted count once each, except one
 * the other side inserted at the same place too: the merge writes that once,
 * and the other side's document already has it. A paragraph the other side
 * deleted and a person kept, as the side's version or as typed text, arrives
 * as a new paragraph too.
 */
function sideChanges(
  input: SideCheckInput,
  layouts: { side: SideLayout; other: SideLayout },
  decisions: Decisions,
): SideChanges {
  const { base, side, other } = input;
  const changes: SideChanges = {
    edited: new Map(),
    deleted: new Set(),
    insertions: new TextPool(),
  };
  for (const [gap, indices] of layouts.side.insertedBefore) {
    const twins = new TextPool();
    for (const index of layouts.other.insertedBefore.get(gap) ?? [])
      twins.add(signature(other.blocks[index]));
    for (const index of indices)
      if (!twins.take(signature(side.blocks[index])))
        changes.insertions.add(normText(side.blocks[index].text));
  }
  layouts.side.indexOf.forEach((sideIndex, baseIndex) => {
    if (sideIndex < 0) {
      changes.deleted.add(baseIndex);
      return;
    }
    const text = normText(side.blocks[sideIndex].text);
    if (signature(side.blocks[sideIndex]) !== signature(base.blocks[baseIndex]))
      changes.edited.set(baseIndex, text);
    const deletedByOther = layouts.other.indexOf[baseIndex] < 0;
    if (decisions.decided.has(baseIndex) && deletedByOther && !decisions.deleted.has(baseIndex))
      changes.insertions.add(decisions.typed.get(baseIndex) ?? text);
  });
  return changes;
}

/**
 * Check one side's changes against the merged document; returns how many of
 * them were confirmed and adds a message to `residue` for each problem.
 */
function checkSide(
  input: SideCheckInput,
  decisions: Decisions,
  mergedTexts: Set<string>,
  residue: string[],
): number {
  const { base, side, other, merged, sideName, otherName, sideKey } = input;
  const otherKey = sideKey === 'main' ? 'branch' : 'main';
  // the starting point's paragraphs the winner of a replace conflict kept, where the other side lost
  const keptByDecision = new Set(
    decisions.replaced
      .filter((region) => region.loser === otherKey)
      .flatMap((region) => [
        ...base.blocks.slice(region.from, region.to).map((block) => normText(block.text)),
        ...region.kept,
      ]),
  );
  const otherLayout = input.layouts.other;
  /** Whether what became of a moved paragraph is the other side's doing or a decision, not the move's to carry. */
  const movedElsewhere = (move: ParagraphMove): boolean => {
    if (decisions.decided.has(move.base)) return true;
    if (input.moves.other.some((one) => one.base === move.base)) return true;
    const at = otherLayout.indexOf[move.base];
    return at < 0 || signature(other.blocks[at]) !== signature(base.blocks[move.base]);
  };
  /** Whether the paragraph's edit is in the merged document combined with the other side's (E7). */
  const combinedIn = (baseIndex: number | null, now: DocBlock): boolean => {
    const at = baseIndex === null ? -1 : otherLayout.indexOf[baseIndex];
    if (baseIndex === null || at < 0) return false;
    const [mainText, draftText] =
      sideKey === 'main' ? [now.text, other.blocks[at].text] : [other.blocks[at].text, now.text];
    const both = combineWords(base.blocks[baseIndex].text, mainText, draftText);
    return both !== undefined && mergedTexts.has(normText(both.text));
  };
  let confirmed = 0;
  for (const block of diffDocs(base, side).blocks) {
    if (block.status !== 'modified' && block.status !== 'inserted') continue;
    if (onlyReformatted(block)) continue;
    const text = normText(
      side.blocks[must(block.newIndex, 'new index of a changed paragraph')].text,
    );
    if (block.status === 'modified' && decisions.decided.has(must(block.oldIndex, 'old index')))
      continue;
    if (!text || (block.status === 'inserted' && decisions.dropped[sideKey].has(text))) continue;
    // a paragraph the side moved, which the other side deleted, changed or moved too, or a person decided
    const move =
      block.status === 'inserted'
        ? input.moves.side.find((one) => one.index === block.newIndex)
        : undefined;
    if (move && !mergedTexts.has(text) && movedElsewhere(move)) continue;
    if (!mergedTexts.has(text)) {
      const was = block.oldIndex === null ? undefined : base.blocks[block.oldIndex];
      const now = side.blocks[must(block.newIndex, 'new index')];
      // a table merged cell by cell: the side's cells are in it
      const carried =
        block.status === 'modified' &&
        (merged.blocks.some((candidate) => cellsCarried(was, now, candidate)) ||
          combinedIn(block.oldIndex, now));
      if (!carried) {
        residue.push(
          `${sideName}’s paragraph “${quote(text)}” is missing from the merged document.`,
        );
        continue;
      }
    }
    confirmed++;
  }

  const { layouts } = input;
  const otherToBase = new Map<number, number>();
  layouts.other.indexOf.forEach((otherIndex, baseIndex) => {
    if (otherIndex >= 0) otherToBase.set(otherIndex, baseIndex);
  });
  // the other side's moved paragraph is the starting point's it moved
  for (const move of input.moves.other)
    if (!otherToBase.has(move.index)) otherToBase.set(move.index, move.base);
  const changes = sideChanges(input, layouts, decisions);
  // the other side's edit of a paragraph this side moved goes with the move, to where it went
  for (const move of input.moves.side) {
    const at = layouts.other.indexOf[move.base];
    if (!move.edited && at >= 0) changes.insertions.add(normText(other.blocks[at].text));
  }
  /** what a decided paragraph may read: an edit, a typed wording, the starting point's */
  const decidedTexts = new Set([
    ...changes.edited.values(),
    ...decisions.typed.values(),
    ...[...decisions.decided].map((index) => normText(base.blocks[index]?.text ?? '')),
  ]);
  /** Whether removing the other side's paragraph is the side's deletion or a person's decision. */
  const removalExplained = (baseIndex: number | undefined): boolean =>
    baseIndex !== undefined && (changes.deleted.has(baseIndex) || decisions.decided.has(baseIndex));

  const toMerged = diffDocs(other, merged).blocks;
  // where a side moved paragraphs, one the diff reads as deleted here and inserted there, the
  // same wording, is the order: which of two paragraphs moved is the alignment's guess
  const reordered = { deleted: new TextPool(), inserted: new TextPool() };
  if (input.moves.side.length || input.moves.other.length) {
    const deleted = new TextPool();
    for (const block of toMerged)
      if (block.status === 'deleted')
        deleted.add(normText(other.blocks[must(block.oldIndex, 'old index')].text));
    for (const block of toMerged) {
      if (block.status !== 'inserted') continue;
      const text = normText(merged.blocks[must(block.newIndex, 'new index')].text);
      if (deleted.take(text)) {
        reordered.deleted.add(text);
        reordered.inserted.add(text);
      }
    }
  }
  for (const block of toMerged) {
    if (block.status === 'same' || onlyReformatted(block)) continue;
    const otherIndex = block.oldIndex;
    const baseIndex = otherIndex === null ? undefined : otherToBase.get(otherIndex);
    if (block.status === 'deleted') {
      const text = normText(other.blocks[must(otherIndex, 'old index')].text);
      if (!text || removalExplained(baseIndex) || reordered.deleted.take(text)) continue;
      if (baseIndex === undefined && decisions.dropped[otherKey].has(text)) continue;
      residue.push(
        baseIndex === undefined
          ? `${otherName}’s new paragraph “${quote(text)}” is missing from the merged document.`
          : `Paragraph “${quote(text)}” disappeared although ${sideName.toLowerCase()} did not delete it.`,
      );
      continue;
    }
    const text = normText(merged.blocks[must(block.newIndex, 'new index')].text);
    if (!text) continue;
    if (block.status === 'modified') {
      // the side's own edit of this very paragraph, or a person's decision about it
      const sameParagraph =
        baseIndex !== undefined &&
        (decisions.decided.has(baseIndex) || changes.edited.get(baseIndex) === text);
      if (sameParagraph) continue;
      // a table merged cell by cell: where it differs from the other side's, it holds this side's cells
      const sideIndex = baseIndex === undefined ? -1 : layouts.side.indexOf[baseIndex];
      // both sides' edits of the paragraph, in words apart: the three texts' combination (E7)
      if (baseIndex !== undefined && otherIndex !== null && sideIndex >= 0) {
        const [mainText, draftText] =
          sideKey === 'main'
            ? [side.blocks[sideIndex].text, other.blocks[otherIndex].text]
            : [other.blocks[otherIndex].text, side.blocks[sideIndex].text];
        const both = combineWords(base.blocks[baseIndex].text, mainText, draftText);
        if (both && normText(both.text) === text) continue;
      }
      if (
        baseIndex !== undefined &&
        otherIndex !== null &&
        sideIndex >= 0 &&
        cellsExplained(
          other.blocks[otherIndex],
          merged.blocks[must(block.newIndex, 'new index')],
          base.blocks[baseIndex],
          side.blocks[sideIndex],
        )
      )
        continue;
      // otherwise the paragraph was replaced: one removed, another put in its place; the one
      // removed may be the other side's own new paragraph, dropped by a decided replace
      const otherText = normText(other.blocks[must(otherIndex, 'old index')].text);
      const droppedByDecision =
        baseIndex === undefined && decisions.dropped[otherKey].has(otherText);
      if ((removalExplained(baseIndex) || droppedByDecision) && changes.insertions.take(text))
        continue;
      // a rewrite in place a person did not choose: the paragraph reads as decided
      if (droppedByDecision && decidedTexts.has(text)) continue;
    } else if (reordered.inserted.take(text) || changes.insertions.take(text)) continue;
    if (keptByDecision.has(text) || decisions.restored.has(text)) continue;
    residue.push(`Unexplained paragraph (compared with ${otherName}): “${quote(text)}”.`);
  }
  return confirmed;
}

export function selfCheckDocx(
  base: DocModel,
  main: DocModel,
  draft: DocModel,
  merged: DocModel,
  conflicts: MergeConflict[],
): SelfCheckResult {
  const residue: string[] = [];
  const decisions = decisionsOf(conflicts);
  const mergedTexts = new Set(merged.blocks.map((block) => normText(block.text)));
  const layouts = movesAlike(
    base,
    { main, branch: draft },
    {
      main: sideLayout(alignBlocks(base, main), base.blocks.length),
      branch: sideLayout(alignBlocks(base, draft), base.blocks.length),
    },
  );
  const moved = {
    main: paragraphMoves(base, main, layouts.main),
    branch: paragraphMoves(base, draft, layouts.branch),
  };
  const fromDraft = checkSide(
    {
      base,
      side: draft,
      other: main,
      merged,
      sideName: 'The draft',
      otherName: 'Main',
      sideKey: 'branch',
      moves: { side: moved.branch, other: moved.main },
      layouts: { side: layouts.branch, other: layouts.main },
    },
    decisions,
    mergedTexts,
    residue,
  );
  const fromMain = checkSide(
    {
      base,
      side: main,
      other: draft,
      merged,
      sideName: 'Main',
      otherName: 'the draft',
      sideKey: 'main',
      moves: { side: moved.main, other: moved.branch },
      layouts: { side: layouts.main, other: layouts.branch },
    },
    decisions,
    mergedTexts,
    residue,
  );
  const items = checkDocItems(base, main, draft, merged);
  residue.push(...items.residue);
  residue.push(...faultResidue(merged.faults ?? [], 'Word'));
  return {
    ok: residue.length === 0,
    confirmed: {
      fromMain: fromMain + items.fromMain,
      fromDraft: fromDraft + items.fromDraft,
      decisions: decisions.count,
    },
    residue: [...new Set(residue)],
  };
}

/** Each version's headers, footers and notes, by key, the notes keyed by the written paragraph holding them. */
function docItemTexts(
  version: DocModel,
  written: DocModel,
): Map<string, { label: string; text: string }> {
  const out = new Map<string, { label: string; text: string }>();
  for (const item of version.headersFooters ?? [])
    out.set(item.key, {
      label: `the ${item.label.charAt(0).toLowerCase()}${item.label.slice(1)}`,
      text: item.text,
    });
  if (!version.notes?.length) return out;
  const map = new Map<number, number>();
  if (version !== written)
    for (const pair of alignBlocks(version, written))
      if (pair.a !== null && pair.b !== null) map.set(pair.a, pair.b);
  const notes = keyedNotes(
    version.notes,
    (block) => (version === written ? block : map.get(block)),
    'gone',
  );
  for (const [key, note] of notes) {
    // a note whose paragraph is not in the written file goes with the paragraph, which the check above holds
    if (!note.mapped) continue;
    const ordinal = Number(key.split(':').at(-1));
    out.set(key, {
      label: `the ${noteLabel(note.kind, note.at, ordinal).toLowerCase()}`,
      text: note.text,
    });
  }
  return out;
}

/** Headers, footers and notes, each held to the three-way rule on its own. */
function checkDocItems(base: DocModel, main: DocModel, draft: DocModel, written: DocModel) {
  const [b, m, d, w] = [base, main, draft, written].map((version) =>
    docItemTexts(version, written),
  );
  const result = { residue: [] as string[], fromMain: 0, fromDraft: 0 };
  const keys = new Set([...b.keys(), ...m.keys(), ...d.keys(), ...w.keys()]);
  for (const key of keys) {
    const [was, ours, theirs, is] = [b, m, d, w].map((list) => list.get(key)?.text);
    const label = (w.get(key) ?? d.get(key) ?? m.get(key) ?? b.get(key))?.label ?? key;
    if (ours === theirs) {
      if (is !== ours)
        result.residue.push(
          `${label.charAt(0).toUpperCase()}${label.slice(1)} in the merged file differs from both versions.`,
        );
    } else if (ours === was) {
      if (is === theirs) result.fromDraft++;
      else result.residue.push(`The draft’s change to ${label} did not arrive in the merged file.`);
    } else if (theirs === was) {
      if (is === ours) result.fromMain++;
      else result.residue.push(`Main’s change to ${label} did not arrive in the merged file.`);
    } else if (is !== ours && is !== theirs && is !== was)
      result.residue.push(
        `${label.charAt(0).toUpperCase()}${label.slice(1)} in the merged file is neither version’s nor the starting point’s.`,
      );
  }
  return result;
}
