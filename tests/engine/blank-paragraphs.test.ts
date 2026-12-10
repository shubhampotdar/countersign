/**
 * An empty paragraph typed into, or a paragraph cleared, is the same paragraph
 * changed, not one deleted and another inserted (real-files: TestTableCellAlign.docx).
 */
import { describe, expect, it } from 'vitest';
import { diffDocs } from '../../src/engine/docx/diff';
import type { DocModel } from '../../src/engine/docx/parse';

const doc = (...texts: string[]): DocModel => ({
  blocks: texts.map((text, index) => ({ index, kind: 'p', text })),
});

describe('an empty paragraph', () => {
  it('typed into between two kept paragraphs is modified', () => {
    const diff = diffDocs(doc('One.', '', 'Three.'), doc('One.', 'Two words.', 'Three.'));
    expect(diff.counts).toMatchObject({ modified: 1, inserted: 0, deleted: 0, wordsAdded: 2 });
    expect(diff.blocks[1]).toMatchObject({ status: 'modified', oldIndex: 1, newIndex: 1 });
  });

  it('cleared is modified', () => {
    const diff = diffDocs(doc('One.', 'Two words.', 'Three.'), doc('One.', '', 'Three.'));
    expect(diff.counts).toMatchObject({ modified: 1, inserted: 0, deleted: 0, wordsRemoved: 2 });
  });

  it('typed into at the end of the document is modified', () => {
    const diff = diffDocs(doc('One.', ''), doc('One.', 'Added.'));
    expect(diff.counts).toMatchObject({ modified: 1, inserted: 0 });
  });

  it('is not paired when more than one paragraph changed there', () => {
    const diff = diffDocs(doc('One.', '', 'Three.'), doc('One.', 'Two.', 'And two.', 'Three.'));
    expect(diff.counts).toMatchObject({ modified: 0, inserted: 2 });
  });
});
