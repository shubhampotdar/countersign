/**
 * Pure helpers of the document diff view: keys, classes and titles for each
 * changed paragraph, Previous/Next arithmetic, and which paragraphs fold away.
 */
import type { BlockDiff } from '../../../engine/browser';
import type { CommentThread } from '../../../shared/api/change-requests';

/** How much of the changed wording a list row previews. */
const PREVIEW_CHARS = 90;

/** Each old and each new paragraph appears in one entry of the diff, so the pair names it. */
export function blockKey(block: BlockDiff): string {
  return `${block.oldIndex ?? '-'}:${block.newIndex ?? '-'}`;
}

export function sectionName(block: BlockDiff): string {
  return block.section ?? 'the preamble';
}

/** The half of a moved paragraph left where it was (the other half is where it went). */
export function isMoveOrigin(block: BlockDiff): boolean {
  return block.move?.to !== undefined;
}

export function blockClass(block: BlockDiff): string {
  if (block.move) return isMoveOrigin(block) ? 'b-move-from' : 'b-move';
  if (block.status === 'inserted') return 'b-ins';
  if (block.status === 'deleted') return 'b-del';
  if (block.status === 'modified') return 'b-mod';
  return '';
}

export function blockTestId(block: BlockDiff): string {
  if (block.move) return isMoveOrigin(block) ? 'blk-moved-away' : 'blk-moved';
  return `blk-${block.status}`;
}

/** Side by side: the old column tints deletions and edits, the new column insertions and edits. */
export function sideClass(block: BlockDiff, side: 'before' | 'after'): string {
  if (block.status === 'modified') return 'b-mod';
  if (side === 'before' && block.status === 'deleted') return 'b-del';
  if (side === 'after' && block.status === 'inserted') return 'b-ins';
  return '';
}

export function changeSwatch(block: BlockDiff): string {
  if (block.move) return 'move';
  if (block.status === 'inserted') return 'ins';
  if (block.status === 'deleted') return 'del';
  return 'input';
}

export function changeTitle(block: BlockDiff): string {
  if (block.move) return block.move.edited ? 'Paragraph moved and edited' : 'Paragraph moved';
  if (block.status === 'inserted') return 'Paragraph added';
  if (block.status === 'deleted') return 'Paragraph removed';
  if (block.formatChanged && !wordingChanged(block)) return 'Formatting changed';
  return 'Wording changed';
}

export function typeBadge(block: BlockDiff): { tone: string; label: string } {
  if (block.move) return { tone: 'move', label: 'Moved' };
  if (block.status === 'inserted') return { tone: 'ins', label: 'Added' };
  if (block.status === 'deleted') return { tone: 'del', label: 'Removed' };
  if (block.formatChanged && !wordingChanged(block))
    return { tone: 'input', label: 'Formatting changed' };
  if (block.status === 'modified') return { tone: 'input', label: 'Wording changed' };
  return { tone: 'none', label: 'Unchanged' };
}

export function paragraphTitle(block: BlockDiff): string {
  if (block.newIndex !== null) return `Paragraph ${block.newIndex + 1}`;
  return `Removed paragraph (was ${(block.oldIndex ?? 0) + 1})`;
}

/** Whether any of a paragraph's words changed (a paragraph only reformatted has none). */
function wordingChanged(block: BlockDiff): boolean {
  return block.segments.some((s) => s.op !== 'eq');
}

/** The changed words of a paragraph, joined, for a one-line preview. */
export function changedWords(block: BlockDiff): string {
  if (block.formatChanged && !wordingChanged(block))
    return 'Formatting only: the wording is the same';
  return block.segments
    .filter((s) => s.op !== 'eq')
    .map((s) => s.text.trim())
    .join(' … ')
    .slice(0, PREVIEW_CHARS);
}

/**
 * "3 of 12", "12 changes", "no changes". With nothing to step through but something else listed
 * (items, what is also different), it is not "no changes".
 */
export function navPosText(position: number, total: number, listsMore: boolean): string {
  if (!total) return listsMore ? 'nothing to step through' : 'no changes';
  if (position < 0) return `${total} changes`;
  return `${position + 1} of ${total}`;
}

/** Where Previous/Next lands: wraps around, and starts from either end when nothing is selected. */
export function stepIndex(position: number, direction: 1 | -1, total: number): number {
  if (position >= 0) return (position + direction + total) % total;
  return direction === 1 ? 0 : total - 1;
}

export type PageItem = { kind: 'block'; index: number } | { kind: 'gap'; from: number; to: number };

/**
 * What the page shows, in order. With `onlyChanges`, two or more unchanged
 * paragraphs in a row (without comments) fold into one gap, unless that gap
 * was expanded.
 */
export function pageItems(
  blocks: BlockDiff[],
  onlyChanges: boolean,
  expanded: ReadonlySet<number>,
  hasThreads: (block: BlockDiff) => boolean,
): PageItem[] {
  const foldable = (block: BlockDiff): boolean => block.status === 'same' && !hasThreads(block);
  const items: PageItem[] = [];
  let i = 0;
  while (i < blocks.length) {
    let last = i;
    if (onlyChanges && foldable(blocks[i])) {
      while (last + 1 < blocks.length && foldable(blocks[last + 1])) last++;
    }
    // a run is known by its first paragraph; once expanded, all of it shows
    if (last > i && !expanded.has(i)) {
      items.push({ kind: 'gap', from: i, to: last });
    } else {
      for (let index = i; index <= last; index++) items.push({ kind: 'block', index });
    }
    i = last + 1;
  }
  return items;
}

/** Comment threads by the paragraph they are on (outdated ones are listed elsewhere). */
export function threadsByBlock(threads: CommentThread[]): Map<number, CommentThread[]> {
  const byBlock = new Map<number, CommentThread[]>();
  for (const thread of threads) {
    const block = thread.anchor?.block;
    if (block === undefined || thread.outdated) continue;
    byBlock.set(block, [...(byBlock.get(block) ?? []), thread]);
  }
  return byBlock;
}
