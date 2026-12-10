/**
 * Headers, footers and notes in a merge (fourth review, item 8). Which header
 * a page shows hangs on switches of their own: "different first page"
 * (w:titlePg) and "different odd and even pages" (settings.xml). A header one
 * side adds or removes brings its switch with it. A note's edit is an edit of
 * its paragraph: lost to the other side's deletion or rewrite only by a
 * decision, never silently.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { validatePackage } from '../../src/engine/common/validate';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import type { Resolutions } from '../../src/engine/types';
import { docWithItems, type DocBook } from './builders/doc-items';

async function merge3(base: DocBook, main: DocBook, draft: DocBook, resolutions: Resolutions = {}) {
  const files = { base: docWithItems(base), main: docWithItems(main), branch: docWithItems(draft) };
  const models = await Promise.all([files.base, files.main, files.branch].map((f) => parseDocx(f)));
  const merged = docxEngine.merge(models[0], models[1], models[2], resolutions);
  const out = await merged.write(files);
  const zip = await JSZip.loadAsync(out.buffer);
  const part = async (name: string): Promise<string> =>
    (await zip.file(name)?.async('string')) ?? '';
  const written = await parseDocx(out.buffer);
  return {
    conflicts: merged.conflicts,
    document: await part('word/document.xml'),
    settings: await part('word/settings.xml'),
    footnotes: await part('word/footnotes.xml'),
    written,
    check: merged.selfCheck(written),
    problems: validatePackage(out.buffer),
  };
}

const bodySection = (document: string): string =>
  document.slice(document.indexOf('<w:sectPr>', document.lastIndexOf('</w:p>')));

describe('the first-page switch', () => {
  const plain: DocBook = { paragraphs: ['a', 'b'], header: 'H' };
  const edited: DocBook = { paragraphs: ['a main', 'b'], header: 'H' };
  const cover: DocBook = { ...plain, firstHeader: 'COVER' };

  it('comes with a first-page header the draft added', async () => {
    const out = await merge3(plain, edited, cover);
    expect(bodySection(out.document)).toContain('<w:titlePg/>');
    expect(out.written.headersFooters?.map((item) => item.text)).toEqual(['H', 'COVER']);
    expect(out.problems).toEqual([]);
  });

  it('goes with a first-page header the draft removed', async () => {
    const out = await merge3(cover, { ...cover, paragraphs: ['a main', 'b'] }, plain);
    expect(bodySection(out.document)).not.toContain('titlePg');
    expect(out.written.headersFooters?.map((item) => item.text)).toEqual(['H']);
  });

  it('is read from the section’s own properties, not a tracked change’s old ones', async () => {
    const tracked = { ...plain, trackedSection: true };
    const out = await merge3(
      tracked,
      { ...tracked, paragraphs: ['a main', 'b'] },
      { ...tracked, header: 'H2' },
    );
    const section = bodySection(out.document);
    expect(section.replace(/<w:sectPrChange[\s\S]*$/, '')).not.toContain('titlePg');
    expect(section).toContain('<w:sectPrChange w:id="90"');
    expect(out.written.headersFooters?.map((item) => item.text)).toEqual(['H2']);
    expect(out.problems).toEqual([]);
  });
});

describe('the odd-and-even switch', () => {
  const plain: DocBook = { paragraphs: ['a', 'b'], header: 'H', settings: true };
  const even: DocBook = { ...plain, evenHeader: 'EVEN' };

  it('comes with an even-page header the draft added', async () => {
    const out = await merge3(plain, { ...plain, paragraphs: ['a main', 'b'] }, even);
    expect(out.settings).toMatch(
      /<w:defaultTabStop [^>]*\/><w:evenAndOddHeaders\/><w:characterSpacingControl /,
    );
    expect(out.written.headersFooters?.map((item) => item.text)).toEqual(['H', 'EVEN']);
    expect(out.problems).toEqual([]);
  });

  it('goes with an even-page header the draft removed', async () => {
    const out = await merge3(even, { ...even, paragraphs: ['a main', 'b'] }, plain);
    expect(out.settings).not.toContain('evenAndOddHeaders');
  });
});

describe('a header several sections share', () => {
  it('edited by the draft, is the draft’s in every section, from one part', async () => {
    const shared: DocBook = { paragraphs: ['a', 'b', 'c'], header: 'H', sectionBreaks: 2 };
    const out = await merge3(
      shared,
      { ...shared, paragraphs: ['a main', 'b', 'c'] },
      { ...shared, header: 'H2' },
    );
    expect(out.written.headersFooters?.map((item) => item.text)).toEqual(['H2', 'H2', 'H2']);
    expect(
      new Set([...out.document.matchAll(/w:headerReference [^>]*r:id="([^"]+)"/g)].map((m) => m[1]))
        .size,
    ).toBe(1);
    expect(out.problems).toEqual([]);
  });
});

describe('a footnote the draft edited', () => {
  const base: DocBook = {
    paragraphs: ['one', { text: 'The rent is two hundred', notes: ['n2'] }, 'three'],
  };
  const draft: DocBook = {
    paragraphs: ['one', { text: 'The rent is two hundred', notes: ['n2 edited'] }, 'three'],
  };

  it('in a paragraph Main deleted, is a paragraph delete/edit conflict', async () => {
    const out = await merge3(base, { paragraphs: ['one', 'three'] }, draft);
    expect(out.conflicts.map((c) => [c.kind, c.description])).toEqual([
      [
        'paragraph-delete-edit',
        'Main deleted this paragraph, but this draft edited its footnotes or endnotes.',
      ],
    ]);
    const kept = await merge3(base, { paragraphs: ['one', 'three'] }, draft, {
      [out.conflicts[0].id]: 'keep',
    });
    expect(kept.written.blocks.map((block) => block.text)).toEqual([
      'one',
      'The rent is two hundred',
      'three',
    ]);
    expect(kept.written.notes?.map((note) => note.text)).toEqual(['n2 edited']);
  });

  it('in a paragraph Main reworded keeping the note, arrives', async () => {
    const out = await merge3(
      base,
      { paragraphs: ['one', { text: 'The rent is two hundred and ten', notes: ['n2'] }, 'three'] },
      draft,
    );
    expect(out.conflicts).toEqual([]);
    expect(out.written.notes?.map((note) => note.text)).toEqual(['n2 edited']);
  });

  it('in a paragraph Main reworded dropping the note, is a paragraph conflict', async () => {
    const main: DocBook = { paragraphs: ['one', 'The rent is two hundred and ten', 'three'] };
    const out = await merge3(base, main, draft);
    expect(out.conflicts.map((c) => [c.kind, c.description])).toEqual([
      [
        'paragraph',
        'Both Main and this draft changed this paragraph differently: its footnotes or endnotes too, so one version is kept whole.',
      ],
    ]);
    const drafts = await merge3(base, main, draft, { [out.conflicts[0].id]: 'branch' });
    expect(drafts.written.notes?.map((note) => note.text)).toEqual(['n2 edited']);
    expect(drafts.check.ok).toBe(true);
  });
});
