/**
 * Folding unchanged paragraphs in the document diff view
 * (`pageItems` in src/web/components/doc-diff/items.ts).
 */
import { describe, expect, it } from 'vitest';
import type { BlockDiff } from '../../src/engine/docx/diff';
import { pageItems } from '../../src/web/components/doc-diff/items';

function block(status: BlockDiff['status'], index: number): BlockDiff {
  return { status, oldIndex: index, newIndex: index, segments: [] };
}

/** same, same, same, modified, same, inserted, same, same */
const statuses: BlockDiff['status'][] = [
  'same',
  'same',
  'same',
  'modified',
  'same',
  'inserted',
  'same',
  'same',
];
const blocks = statuses.map((status, index) => block(status, index));
const noThreads = (): boolean => false;
const commentOnSecond = (b: BlockDiff): boolean => b.newIndex === 1;

describe('pageItems', () => {
  it('shows every paragraph when not limited to changes', () => {
    expect(pageItems(blocks, false, new Set(), noThreads)).toHaveLength(blocks.length);
  });

  it('folds two or more unchanged paragraphs in a row into one gap, but not a single one', () => {
    expect(pageItems(blocks, true, new Set(), noThreads)).toEqual([
      { kind: 'gap', from: 0, to: 2 },
      { kind: 'block', index: 3 },
      { kind: 'block', index: 4 },
      { kind: 'block', index: 5 },
      { kind: 'gap', from: 6, to: 7 },
    ]);
  });

  it('shows every paragraph of an expanded gap, not only its first', () => {
    expect(pageItems(blocks, true, new Set([0]), noThreads)).toEqual([
      { kind: 'block', index: 0 },
      { kind: 'block', index: 1 },
      { kind: 'block', index: 2 },
      { kind: 'block', index: 3 },
      { kind: 'block', index: 4 },
      { kind: 'block', index: 5 },
      { kind: 'gap', from: 6, to: 7 },
    ]);
  });

  it('never folds away a paragraph with comments', () => {
    expect(pageItems(blocks, true, new Set(), commentOnSecond).slice(0, 3)).toEqual([
      { kind: 'block', index: 0 },
      { kind: 'block', index: 1 },
      { kind: 'block', index: 2 },
    ]);
  });
});
