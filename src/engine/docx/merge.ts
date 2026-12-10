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
import type { AlignPair } from '../common/align';
import { ConflictLog, typedText } from '../common/conflicts';
import type { ConflictVersion, MergeConflict, Resolutions } from '../types';
import { alignBlocks, DocWork, normText, sectionLabels, wordSegments } from './diff';
import type { DocBlock, DocModel } from './parse';

export interface DocOrigin {
  side: 'main' | 'branch' | 'base';
  index: number;
  /** replacement text typed while resolving a conflict */
  customText?: string;
}

export interface DocMergeResult {
  origins: DocOrigin[];
  model: DocModel;
  conflicts: MergeConflict[];
  unresolved: MergeConflict[];
  stats: { fromMain: number; fromBranch: number; both: number; inserted: number; deleted: number };
  /**
   * What the merge simplified because the work it would take was over budget,
   * one plain sentence each; absent when nothing was.
   */
  notices?: string[];
}

type Side = 'main' | 'branch';

/** What makes two paragraphs the same: kind, style and wording (whitespace aside). */
export function signature(block: DocBlock | undefined): string {
  return block ? `${block.kind}|${block.style ?? ''}|${normText(block.text)}` : '∅';
}

/** One side's paragraphs seen from the starting point. */
export interface SideLayout {
  /** base index -> this side's index (-1 when this side deleted the paragraph) */
  indexOf: number[];
  /** base index of the paragraph after the gap -> paragraphs this side inserted there, in order */
  insertedBefore: Map<number, number[]>;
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
): MergeConflict {
  const deleter = deletedBy === 'main' ? 'Main' : 'This draft';
  const editor = deletedBy === 'main' ? 'this draft' : 'Main';
  const owner = deletedBy === 'main' ? 'the draft' : 'Main';
  return {
    id: `paradel|${index}`,
    kind: 'paragraph-delete-edit',
    sheet: 'Document',
    location: `Paragraph ${index + 1} (at the starting point)`,
    label: section,
    description: `${deleter} deleted this paragraph, but ${editor} edited it.`,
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

function editEditConflict(
  index: number,
  mainIndex: number,
  section: string,
  base: DocBlock,
  main: DocBlock,
  branch: DocBlock,
  work: DocWork,
): MergeConflict {
  return {
    id: `para|${index}`,
    kind: 'paragraph',
    sheet: 'Document',
    location: `Paragraph ${mainIndex + 1}`,
    label: section,
    description: 'Both Main and this draft changed this paragraph differently.',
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

export function mergeDocs(
  base: DocModel,
  main: DocModel,
  branch: DocModel,
  resolutions: Resolutions = {},
): DocMergeResult {
  const log = new ConflictLog(resolutions);
  const work = new DocWork();
  const baseLength = base.blocks.length;
  const mainLayout = sideLayout(alignBlocks(base, main, work), baseLength);
  const branchLayout = sideLayout(alignBlocks(base, branch, work), baseLength);
  const sections = sectionLabels(base);
  const stats = { fromMain: 0, fromBranch: 0, both: 0, inserted: 0, deleted: 0 };
  const origins: DocOrigin[] = [];

  for (let gap = 0; gap <= baseLength; gap++) {
    // paragraphs inserted here: Main's first, the draft's after; one inserted by both appears once
    const mainInserted = mainLayout.insertedBefore.get(gap) ?? [];
    const branchInserted = branchLayout.insertedBefore.get(gap) ?? [];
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
    if (gap === baseLength) break;

    const baseBlock = base.blocks[gap];
    const mainIndex = mainLayout.indexOf[gap];
    const branchIndex = branchLayout.indexOf[gap];
    const mainBlock = mainIndex >= 0 ? main.blocks[mainIndex] : undefined;
    const branchBlock = branchIndex >= 0 ? branch.blocks[branchIndex] : undefined;
    const section = sections[gap] ? `${sections[gap]}` : `Paragraph ${gap + 1}`;
    if (!mainBlock && !branchBlock) {
      stats.deleted++;
      continue;
    }
    if (!mainBlock || !branchBlock) {
      // deleted on one side: gone, unless the other side edited it
      const deletedBy: Side = mainBlock ? 'branch' : 'main';
      const kept = mainBlock ?? branchBlock;
      if (signature(kept) === signature(baseBlock)) {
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
    const mainUnchanged = signature(mainBlock) === signature(baseBlock);
    const branchUnchanged = signature(branchBlock) === signature(baseBlock);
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
    return {
      ...source,
      index,
      text: origin.customText ?? source.text,
      runs: origin.customText !== undefined ? [{ text: origin.customText }] : source.runs,
    };
  };
  const result: DocMergeResult = {
    origins,
    model: { blocks: origins.map(blockAt) },
    conflicts: log.conflicts,
    unresolved: log.unresolved(),
    stats,
  };
  const notices = work.notices('merge');
  if (notices.length) result.notices = notices;
  return result;
}
