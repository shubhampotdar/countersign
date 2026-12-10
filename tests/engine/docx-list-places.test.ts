/**
 * A list used only in a header, a footnote, a comment or a text box (the
 * ninth review, not reached). The merge renumbers a list the draft added
 * under a number Main also used, and keeps defined a list the merged
 * document uses though a side removed it (word-keyed-parts.test.ts); both
 * must count a use wherever a paragraph can be, not in the body alone.
 *
 * WordWithAttachments.docx has a header, footnotes, comments and a text box;
 * each version is given the same list part (lists 1 and 2) to begin with.
 */
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';

const FIXTURE = readFileSync('tests/fixtures/real/docx/WordWithAttachments.docx');
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const level = (format: string) =>
  `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${format}"/><w:lvlText w:val="%1."/></w:lvl>`;
const NUMBERING =
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">` +
  `<w:abstractNum w:abstractNumId="0">${level('decimal')}</w:abstractNum>` +
  `<w:abstractNum w:abstractNumId="1">${level('lowerLetter')}</w:abstractNum>` +
  '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
  '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>';

/** A paragraph in list `id` saying "<word> item". */
const listParagraph = (id: number, word: string) =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${id}"/></w:numPr></w:pPr><w:r><w:t>${word} item</w:t></w:r></w:p>`;

type Place = 'header' | 'footnote' | 'comment' | 'text box';

/** The parts to change to put a paragraph in list `id` in `place`, and only there. */
function inPlace(place: Place, id: number, word: string): Record<string, (xml: string) => string> {
  const paragraph = listParagraph(id, word);
  switch (place) {
    case 'header':
      return { 'word/header1.xml': (xml) => xml.replace('</w:hdr>', `${paragraph}</w:hdr>`) };
    case 'comment':
      return {
        'word/comments.xml': (xml) => xml.replace('</w:comment>', `${paragraph}</w:comment>`),
      };
    case 'text box':
      return {
        'word/document.xml': (xml) =>
          xml.replace('</w:txbxContent>', `${paragraph}</w:txbxContent>`),
      };
    case 'footnote':
      // a footnote of its own, referenced from a new paragraph of the body
      return {
        'word/footnotes.xml': (xml) =>
          xml.replace(
            '</w:footnotes>',
            `<w:footnote w:id="7">${paragraph}</w:footnote></w:footnotes>`,
          ),
        'word/document.xml': (xml) =>
          xml.replace(
            /<w:sectPr(?![\s\S]*<w:sectPr)/,
            '<w:p><w:r><w:t>See the note.</w:t></w:r><w:r><w:footnoteReference w:id="7"/></w:r></w:p><w:sectPr',
          ),
      };
  }
}

async function change(
  buf: Buffer,
  edits: Record<string, (xml: string) => string>,
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(buf);
  for (const [path, edit] of Object.entries(edits))
    zip.file(path, edit((await zip.file(path)?.async('string')) ?? ''));
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

/** The fixture with the list part, related and typed. */
async function withLists(): Promise<Buffer> {
  return change(FIXTURE, {
    'word/numbering.xml': () => NUMBERING,
    'word/_rels/document.xml.rels': (xml) =>
      xml.replace(
        '</Relationships>',
        '<Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>',
      ),
    '[Content_Types].xml': (xml) =>
      xml.replace(
        '</Types>',
        '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>',
      ),
  });
}

async function merged(base: Buffer, main: Buffer, draft: Buffer) {
  const [b, m, d] = await Promise.all([base, main, draft].map((file) => docxEngine.parse(file)));
  const result = docxEngine.merge(b, m, d, {});
  expect(result.unresolved).toEqual([]);
  const out = await result.write({ base, main, branch: draft });
  expect(result.selfCheck(await docxEngine.parse(out.buffer)).ok).toBe(true);
  const zip = await JSZip.loadAsync(out.buffer);
  const parts: Record<string, string> = {};
  for (const name of Object.keys(zip.files))
    if (name.endsWith('.xml')) parts[name] = (await zip.file(name)?.async('string')) ?? '';
  return { parts, lost: out.lost ?? [] };
}

/** The list number of the paragraph saying "<word> item", wherever it is. */
const listOf = (parts: Record<string, string>, word: string): string | undefined => {
  for (const xml of Object.values(parts)) {
    const found = new RegExp(
      `<w:numId w:val="(\\d+)"/>(?:(?!</w:p>)[\\s\\S])*?<w:t>${word} item</w:t>`,
    ).exec(xml)?.[1];
    if (found) return found;
  }
  return undefined;
};

/** The numbering part with list 90 added, in list format `abstract`. */
const addNum = (abstract: number) => (xml: string) =>
  xml.replace(
    '</w:numbering>',
    `<w:num w:numId="90"><w:abstractNumId w:val="${abstract}"/></w:num></w:numbering>`,
  );

const PLACES: Place[] = ['header', 'footnote', 'comment', 'text box'];

describe('a list used only in a header, a footnote, a comment or a text box', () => {
  it.each(PLACES)(
    'each side adds list 90, the draft’s used only in a %s: the draft’s renumbered there',
    async (place) => {
      const base = await withLists();
      const main = await change(base, {
        'word/numbering.xml': addNum(0),
        'word/document.xml': (xml) =>
          xml.replace(/<w:sectPr(?![\s\S]*<w:sectPr)/, `${listParagraph(90, 'MAIN')}<w:sectPr`),
      });
      const draft = await change(base, {
        ...inPlace(place, 90, 'DRAFT'),
        'word/numbering.xml': addNum(1),
      });
      const out = await merged(base, main, draft);
      expect(out.lost).toEqual([]);
      const numbering = out.parts['word/numbering.xml'];
      expect(numbering).toContain('<w:num w:numId="90"><w:abstractNumId w:val="0"/></w:num>');
      expect(numbering).toContain('<w:num w:numId="91"><w:abstractNumId w:val="1"/></w:num>');
      expect(listOf(out.parts, 'MAIN')).toBe('90');
      expect(listOf(out.parts, 'DRAFT')).toBe('91');
    },
  );

  it.each(PLACES)(
    'Main removes list 2; the draft adds a paragraph in it only in a %s: it stays defined',
    async (place) => {
      const base = await withLists();
      const main = await change(base, {
        'word/numbering.xml': (xml) => xml.replace(/<w:num w:numId="2">[\s\S]*?<\/w:num>/, ''),
      });
      const draft = await change(base, inPlace(place, 2, 'DRAFT'));
      const out = await merged(base, main, draft);
      expect(out.lost).toEqual([]);
      expect(out.parts['word/numbering.xml']).toMatch(/<w:num w:numId="2">/);
      expect(listOf(out.parts, 'DRAFT')).toBe('2');
    },
  );
});
