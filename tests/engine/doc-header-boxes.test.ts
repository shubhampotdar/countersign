/**
 * Text boxes in headers and footers are read, compared and merged as the
 * body's are (the twelfth review, must 2): a header's text holds its boxes'
 * text, so a side that changed a box changed the header, the other side's
 * changes elsewhere arrive with it, and both changing one differently is a
 * conflict.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import { docWithItems, type DocBook } from './builders/doc-items';

async function merge3(base: DocBook, main: DocBook, draft: DocBook) {
  const files = { base: docWithItems(base), main: docWithItems(main), branch: docWithItems(draft) };
  const models = await Promise.all([files.base, files.main, files.branch].map((f) => parseDocx(f)));
  const merged = docxEngine.merge(models[0], models[1], models[2], {});
  const out = await merged.write(files);
  const zip = await JSZip.loadAsync(out.buffer);
  const written = await parseDocx(out.buffer);
  return {
    conflicts: merged.conflicts,
    // the merged header, wherever the writer put its part
    header: written.headersFooters?.find((item) => item.kind === 'header')?.text ?? '',
    document: (await zip.file('word/document.xml')?.async('string')) ?? '',
    diff: docxEngine.diff(models[0], models[2]),
    check: merged.selfCheck(written),
  };
}

const book = (end: string, header: string, headerBox: string): DocBook => ({
  paragraphs: ['Intro', end],
  header,
  headerBox,
});

describe('a text box in a header', () => {
  it('the draft edits it, Main edits the body: both arrive, and the comparison names the header', async () => {
    const out = await merge3(
      book('End', 'Head', 'Hbox one'),
      book('End Main', 'Head', 'Hbox one'),
      book('End', 'Head', 'Hbox TWO'),
    );
    expect(out.conflicts).toEqual([]);
    expect(out.header).toContain('Hbox TWO');
    expect(out.document).toContain('End Main');
    expect(out.diff.headersFooters?.length).toBe(1);
    expect(out.check.ok).toBe(true);
  });

  it('both edit it differently: a conflict', async () => {
    const out = await merge3(
      book('End', 'Head', 'Hbox one'),
      book('End', 'Head', 'Hbox main'),
      book('End', 'Head', 'Hbox draft'),
    );
    expect(out.conflicts).toHaveLength(1);
    expect(out.conflicts[0].kind).toBe('item');
  });

  it('a header holding only a box: the draft’s edit of it arrives', async () => {
    const out = await merge3(
      book('End', '', 'Only box'),
      book('End Main', '', 'Only box'),
      book('End', '', 'Only box TWO'),
    );
    expect(out.conflicts).toEqual([]);
    expect(out.header).toContain('Only box TWO');
    expect(out.document).toContain('End Main');
    expect(out.check.ok).toBe(true);
  });
});
