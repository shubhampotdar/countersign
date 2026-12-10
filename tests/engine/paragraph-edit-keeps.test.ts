/**
 * A paragraph's text replaced keeps what the paragraph holds besides its
 * text: a note's reference, a comment's, a picture, a bookmark. Found by the
 * one count of changes (review 9, item 12): editing the first paragraph of
 * footnotes.docx removed its footnote.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { redlineDocx } from '../../src/engine/docx/redline';
import { applyParagraphEdits } from '../../src/engine/docx/write';

const FILE = readFileSync(join(__dirname, '../fixtures/real/docx/footnotes.docx'));

describe('a paragraph’s text replaced', () => {
  it('keeps the footnote the paragraph refers to', async () => {
    const model = await docxEngine.parse(FILE);
    const index = model.blocks.findIndex((block) => block.kind === 'p' && block.text.trim());
    const text = `${model.blocks[index].text} Edited.`;
    const edited = await docxEngine.parse(await applyParagraphEdits(FILE, [{ index, text }]));
    const diff = docxEngine.diff(model, edited);
    expect(diff.notes).toEqual([]);
    expect(diff.counts).toMatchObject({ modified: 1, changes: 1 });
    expect(edited.blocks[index].text).toBe(text);
  });

  it('a paragraph inserted after it takes its format, not its footnote', async () => {
    const model = await docxEngine.parse(FILE);
    const index = model.blocks.findIndex((block) => block.kind === 'p' && block.text.trim());
    const out = await applyParagraphEdits(FILE, [{ index, text: 'New.', op: 'insertAfter' }]);
    const diff = docxEngine.diff(model, await docxEngine.parse(out));
    expect(diff.notes).toEqual([]);
    expect(diff.counts).toMatchObject({ inserted: 1, changes: 1 });
  });

  it('and redlined, keeps it in its place among the revisions', async () => {
    const model = await docxEngine.parse(FILE);
    const index = model.blocks.findIndex((block) => block.kind === 'p' && block.text.trim());
    const text = `${model.blocks[index].text} Edited.`;
    const edited = await applyParagraphEdits(FILE, [{ index, text }]);
    const redline = await redlineDocx(FILE, edited, 'Test', new Date('2026-12-11T00:00:00Z'));
    const accepted = docxEngine.diff(
      await docxEngine.parse(edited),
      await docxEngine.parse(redline),
    );
    expect(accepted.notes).toEqual([]);
    expect(accepted.counts).toMatchObject({ modified: 0, changes: 1 });
    expect(accepted.alsoDifferent).toEqual([expect.stringMatching(/tracked/)]);
  });
});
