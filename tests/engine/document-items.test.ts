/**
 * What a document holds besides its body (C3): headers, footers, footnotes
 * and the parts paragraphs point at. Each is compared as its own kind,
 * merged three ways, written into Main's package, and held to the three-way
 * rule by the self-check.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx, type DocModel } from '../../src/engine/docx/parse';
import { must } from '../helpers';
import { docWithItems, type DocBook } from './builders/doc-items';
import { FORMS, inForm, type Form } from './builders/strict';
import { isKind } from '../../src/engine/common/file-kinds';

const BASE: DocBook = {
  paragraphs: ['Intro', { text: 'Claim', notes: ['Source A'] }, 'Outro'],
  header: 'Acme report',
  footer: 'Page',
};

async function merge(form: Form, base: DocBook, main: DocBook, branch: DocBook, resolutions = {}) {
  const files = {
    base: inForm(form, docWithItems(base)),
    main: inForm(form, docWithItems(main)),
    branch: inForm(form, docWithItems(branch)),
  };
  const models = await Promise.all([
    parseDocx(files.base),
    parseDocx(files.main),
    parseDocx(files.branch),
  ]);
  const merged = docxEngine.merge(...(models as [DocModel, DocModel, DocModel]), resolutions);
  const out = await merged.write(files);
  const written = await parseDocx(out.buffer);
  return { merged, out, written, residue: merged.selfCheck(written).residue };
}

const items = (model: DocModel) => ({
  headersFooters: model.headersFooters?.map((item) => `${item.key}=${item.text}`),
  notes: model.notes?.map((note) => `${note.kind}@${note.block}=${note.text}`),
});

describe('reading and comparing', () => {
  it('reads headers, footers and footnotes, and shows each change as its own kind', async () => {
    const before = await parseDocx(docWithItems(BASE));
    expect(items(before)).toEqual({
      headersFooters: ['header:1:default=Acme report', 'footer:1:default=Page'],
      notes: ['footnote@1=Source A'],
    });
    const after = await parseDocx(
      docWithItems({
        ...BASE,
        paragraphs: [
          'New first',
          ...BASE.paragraphs.slice(0, 1),
          { text: 'Claim', notes: ['Source B'] },
          'Outro',
        ],
        header: 'Acme annual report',
      }),
    );
    const diff = docxEngine.diff(before, after);
    expect(diff.headersFooters).toEqual([
      expect.objectContaining({
        kind: 'header',
        key: 'header:1:default',
        label: 'Header',
        change: 'changed',
        before: 'Acme report',
        after: 'Acme annual report',
      }),
    ]);
    // the note moved down a paragraph with its paragraph, and changed
    expect(diff.notes).toEqual([
      expect.objectContaining({
        kind: 'footnote',
        change: 'changed',
        before: 'Source A',
        after: 'Source B',
        block: 2,
      }),
    ]);
    expect(diff.summary).toMatch(/1 header or footer, 1 note changed$/);
  });
});

/** The document of `book` naming the relationships rel:, not r: (the prefix is its own to choose). */
const prefixed = async (form: Form, book: DocBook): Promise<Buffer> => {
  const zip = await JSZip.loadAsync(inForm(form, docWithItems(book)));
  const document = await must(zip.file('word/document.xml'), 'document').async('string');
  zip.file(
    'word/document.xml',
    document.replace('xmlns:r=', 'xmlns:rel=').replace(/(\s)r:(id|embed)=/g, '$1rel:$2='),
  );
  return zip.generateAsync({ type: 'nodebuffer' });
};

// merged in both forms of Open XML (the fifteenth review, must 2)
describe.each(FORMS)('in %s form', (form) => {
  describe('merging', () => {
    it('writes the draft’s header and footnote beside Main’s paragraph, and checks clean', async () => {
      const main = { ...BASE, paragraphs: [...BASE.paragraphs, 'Main added'] };
      const draft = {
        ...BASE,
        header: 'Acme draft header',
        paragraphs: ['Intro', { text: 'Claim', notes: ['Source B'] }, 'Outro'],
      };
      const { merged, written, residue } = await merge(form, BASE, main, draft);
      expect(merged.conflicts).toEqual([]);
      expect(items(written)).toEqual({
        headersFooters: ['header:1:default=Acme draft header', 'footer:1:default=Page'],
        notes: ['footnote@1=Source B'],
      });
      expect(written.blocks.map((block) => block.text)).toEqual([
        'Intro',
        'Claim',
        'Outro',
        'Main added',
      ]);
      expect(residue).toEqual([]);
    });

    it('keeps a note the draft added to a paragraph whose wording stands', async () => {
      const draft = {
        ...BASE,
        paragraphs: [{ text: 'Intro', notes: ['New note'] }, ...BASE.paragraphs.slice(1)],
      };
      const { written, residue } = await merge(form, BASE, BASE, draft);
      expect(items(written).notes).toEqual(['footnote@0=New note', 'footnote@1=Source A']);
      expect(residue).toEqual([]);
    });

    it('carries a paragraph’s picture and link from the draft into Main’s package', async () => {
      const main = { ...BASE, paragraphs: [...BASE.paragraphs], header: 'Main header' };
      main.paragraphs[0] = { text: 'Intro', picture: 'main picture' };
      const draft = {
        ...BASE,
        paragraphs: [
          ...BASE.paragraphs,
          { text: 'Chart', picture: 'draft picture', link: 'https://example.com/a' },
        ],
      };
      const { out, written, residue } = await merge(form, BASE, main, draft);
      expect(residue).toEqual([]);
      expect(written.blocks.at(-1)?.text).toBe('Chartlink');
      const zip = await JSZip.loadAsync(out.buffer);
      const document = await must(zip.file('word/document.xml'), 'document').async('string');
      const rels = await must(zip.file('word/_rels/document.xml.rels'), 'rels').async('string');
      const id = must(
        /<v:imagedata r:id="([^"]+)"\/><\/v:shape><\/w:pict><\/w:r><\/w:p><w:sectPr/.exec(document),
        'the draft picture',
      )[1];
      const target = must(
        new RegExp(`Id="${id}"[^>]*Target="([^"]+)"`).exec(rels),
        'its relationship',
      )[1];
      // Main's picture keeps its name; the draft's, a different picture of the same name, gets a new one
      expect(target).toBe('media/image2.png');
      expect(await must(zip.file('word/media/image2.png'), 'copied').async('string')).toBe(
        'draft picture',
      );
      expect(await must(zip.file('word/media/image1.png'), 'main').async('string')).toBe(
        'main picture',
      );
      const link = must(/<w:hyperlink r:id="([^"]+)"/.exec(document), 'the link')[1];
      expect(rels).toMatch(
        new RegExp(`Id="${link}"[^>]*Target="https://example.com/a" TargetMode="External"`),
      );
    });

    // the server's twelfth look: only Internal, or no TargetMode, is a part inside the package
    it('carries a link whose TargetMode is written in lower case as a web address, unchanged', async () => {
      const draft = {
        ...BASE,
        paragraphs: [
          ...BASE.paragraphs,
          { text: 'See', link: 'https://example.com/a', linkMode: 'external' },
        ],
      };
      const { out, written, residue } = await merge(form, BASE, BASE, draft);
      expect(residue).toEqual([]);
      expect(written.blocks.at(-1)?.text).toBe('Seelink');
      const zip = await JSZip.loadAsync(out.buffer);
      const document = await must(zip.file('word/document.xml'), 'document').async('string');
      const rels = await must(zip.file('word/_rels/document.xml.rels'), 'rels').async('string');
      const link = must(/<w:hyperlink r:id="([^"]+)"/.exec(document), 'the link')[1];
      expect(rels).toMatch(
        new RegExp(`Id="${link}"[^>]*Target="https://example.com/a" TargetMode="external"`),
      );
    });

    it('carries links both sides added under the same id, each to its own address', async () => {
      // the builder numbers links alike on both sides: Main's and the draft's link share an id
      const main = {
        ...BASE,
        paragraphs: [
          'Intro',
          { text: 'Main', link: 'https://main.example/' },
          ...BASE.paragraphs.slice(1),
        ],
      };
      const draft = {
        ...BASE,
        paragraphs: [...BASE.paragraphs, { text: 'Draft', link: 'https://draft.example/' }],
      };
      const { merged, out, residue } = await merge(form, BASE, main, draft);
      expect(merged.conflicts).toEqual([]);
      expect(residue).toEqual([]);
      const zip = await JSZip.loadAsync(out.buffer);
      const document = await must(zip.file('word/document.xml'), 'document').async('string');
      const rels = await must(zip.file('word/_rels/document.xml.rels'), 'rels').async('string');
      const targets = [...document.matchAll(/<w:hyperlink r:id="([^"]+)">/g)].map(
        ([, id]) => must(new RegExp(`Id="${id}"[^>]*Target="([^"]+)"`).exec(rels), id)[1],
      );
      expect(targets).toEqual(['https://main.example/', 'https://draft.example/']);
    });

    it('carries a link only the draft added, with its relationship', async () => {
      const draft = {
        ...BASE,
        paragraphs: [...BASE.paragraphs, { text: 'Draft', link: 'https://draft.example/' }],
      };
      const { out, residue } = await merge(form, BASE, BASE, draft);
      expect(residue).toEqual([]);
      expect(out.notices ?? []).toEqual([]);
      const zip = await JSZip.loadAsync(out.buffer);
      const document = await must(zip.file('word/document.xml'), 'document').async('string');
      const rels = await must(zip.file('word/_rels/document.xml.rels'), 'rels').async('string');
      const id = must(/<w:hyperlink r:id="([^"]+)">/.exec(document), 'the link')[1];
      expect(rels).toMatch(new RegExp(`Id="${id}"[^>]*Target="https://draft.example/"`));
    });

    it('adds a header the draft added, as a part of Main’s package', async () => {
      const draft = { ...BASE, firstHeader: 'Cover page' };
      const { out, written, residue } = await merge(form, BASE, BASE, draft);
      expect(items(written).headersFooters).toContain('header:1:first=Cover page');
      expect(residue).toEqual([]);
      const zip = await JSZip.loadAsync(out.buffer);
      const types = await must(zip.file('[Content_Types].xml'), 'types').async('string');
      expect(types).toMatch(/PartName="\/word\/header2\.xml" ContentType="[^"]*header\+xml"/);
    });

    it('adds a header the draft added where the document names the relationships rel:, not r:', async () => {
      // the prefix is the document's to choose: a reference written as r:id there is unbound
      const files = {
        base: await prefixed(form, BASE),
        main: await prefixed(form, BASE),
        branch: await prefixed(form, { ...BASE, firstHeader: 'Cover page' }),
      };
      const [b, m, d] = await Promise.all(
        [files.base, files.main, files.branch].map((file) => parseDocx(file)),
      );
      const merged = docxEngine.merge(b, m, d, {});
      const out = await merged.write(files);
      const written = await parseDocx(out.buffer);
      expect(items(written).headersFooters).toContain('header:1:first=Cover page');
      expect(merged.selfCheck(written).ok).toBe(true);
      const zip = await JSZip.loadAsync(out.buffer);
      const document = await must(zip.file('word/document.xml'), 'document').async('string');
      expect(document).not.toMatch(/\sr:id=/);
    });

    it('makes a header both sides changed a conflict, and writes the chosen one', async () => {
      const main = { ...BASE, header: 'Main header' };
      const draft = { ...BASE, header: 'Draft header' };
      const first = await merge(form, BASE, main, draft);
      expect(first.merged.conflicts.map((conflict) => [conflict.kind, conflict.location])).toEqual([
        ['item', 'header:1:default'],
      ]);
      expect(items(first.written).headersFooters?.[0]).toBe('header:1:default=Main header');
      expect(first.residue).toEqual([]);
      const second = await merge(form, BASE, main, draft, { 'item|header:1:default': 'branch' });
      expect(items(second.written).headersFooters?.[0]).toBe('header:1:default=Draft header');
      expect(second.residue).toEqual([]);
    });
  });

  describe('the self-check of document items', () => {
    it('names a header and a note that did not arrive', async () => {
      const draft = {
        ...BASE,
        header: 'Draft header',
        paragraphs: ['Intro', { text: 'Claim', notes: ['Source B'] }, 'Outro'],
      };
      const files = {
        base: inForm(form, docWithItems(BASE)),
        main: inForm(form, docWithItems(BASE)),
        branch: inForm(form, docWithItems(draft)),
      };
      const models = await Promise.all([
        parseDocx(files.base),
        parseDocx(files.main),
        parseDocx(files.branch),
      ]);
      const merged = docxEngine.merge(...(models as [DocModel, DocModel, DocModel]), {});
      // Main's file as if it were the merged one
      expect(merged.selfCheck(await parseDocx(files.main)).residue).toEqual([
        'The draft’s change to the header did not arrive in the merged file.',
        'The draft’s change to the footnote 1 in paragraph 2 did not arrive in the merged file.',
      ]);
    });
  });
});

describe('every real document with headers, footers or notes', () => {
  const dir = join(__dirname, '../fixtures/real/docx');
  const cases: Array<[string, string]> = [];
  for (const name of readdirSync(dir).filter((file) => isKind(file, 'docx'))) {
    const parts = Object.keys(unzipSync(readFileSync(join(dir, name))));
    for (const part of parts)
      if (/^word\/(header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(part))
        cases.push([name, part]);
  }

  it.each(cases)('%s: the draft’s edit to %s arrives, and checks clean', async (name, part) => {
    const base = readFileSync(join(dir, name));
    const zip = await JSZip.loadAsync(base);
    const xml = await must(zip.file(part), 'the part').async('string');
    if (!/<w:t(?: [^>]*)?>[^<]/.test(xml)) return;
    zip.file(part, xml.replace(/(<w:t(?: [^>]*)?>)(?=[^<])/, '$1EDITED '));
    const branch = await zip.generateAsync({ type: 'nodebuffer' });
    const [b, m, d] = await Promise.all([parseDocx(base), parseDocx(base), parseDocx(branch)]);
    const merged = docxEngine.merge(b, m, d, {});
    expect(merged.conflicts).toEqual([]);
    const written = await parseDocx((await merged.write({ base, main: base, branch })).buffer);
    expect(items(written)).toEqual(items(d));
    expect(merged.selfCheck(written).residue).toEqual([]);
  });
});
