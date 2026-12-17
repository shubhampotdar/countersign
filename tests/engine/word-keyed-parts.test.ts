/**
 * Styles and lists changed on both sides are merged item by item: a style by
 * its id, a list by its number (review 7, S7). Before, the draft's whole
 * part was dropped when Main had changed any of it, and a style the draft
 * added and used was left undefined.
 *
 * Review 8, items 6 and 10: a list the draft added under a number Main also
 * used for a new list is renumbered, with the draft's paragraphs in it, never
 * refused; a style or list the merged document uses is defined in it, though
 * a side removed it (use beats deletion), and one used and not defined, new
 * to the written file, is a fault.
 */
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { docxEngine } from '../../src/engine/docx/engine';
import { cpuMsSince, cpuStart } from './builders/cpu-time';

const fixture = (name: string): Buffer => readFileSync(`tests/fixtures/real/docx/${name}`);

async function change(
  buf: Buffer,
  edits: Record<string, (xml: string) => string>,
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(buf);
  for (const [path, edit] of Object.entries(edits))
    zip.file(path, edit(await (zip.file(path)?.async('string') ?? '')));
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

async function merged(base: Buffer, main: Buffer, draft: Buffer) {
  const [b, m, d] = await Promise.all([base, main, draft].map((file) => docxEngine.parse(file)));
  const result = docxEngine.merge(b, m, d, {});
  expect(result.unresolved).toEqual([]);
  const out = await result.write({ base, main, branch: draft });
  expect(result.selfCheck(await docxEngine.parse(out.buffer)).ok).toBe(true);
  const zip = await JSZip.loadAsync(out.buffer);
  const part = async (path: string): Promise<string> =>
    (await zip.file(path)?.async('string')) ?? '';
  return {
    styles: await part('word/styles.xml'),
    numbering: await part('word/numbering.xml'),
    body: await part('word/document.xml'),
    lost: out.lost ?? [],
  };
}

/** The style's element in a styles part. */
const style = (xml: string, id: string): string =>
  new RegExp(`<w:style\\b[^>]*w:styleId="${id}"[\\s\\S]*?</w:style>`).exec(xml)?.[0] ?? '';
const inStyle = (id: string, add: string) => (xml: string) =>
  xml.replace(new RegExp(`(w:styleId="${id}">[\\s\\S]*?<w:rPr>)`), `$1${add}`);

describe('styles changed on both sides', () => {
  const base = fixture('heading123.docx');

  it('a style each changed: both changes are in the merged document', async () => {
    const out = await merged(
      base,
      await change(base, { 'word/styles.xml': inStyle('Heading1', '<w:i/>') }),
      await change(base, { 'word/styles.xml': inStyle('Heading2', '<w:color w:val="FF0000"/>') }),
    );
    expect(out.lost).toEqual([]);
    expect(style(out.styles, 'Heading1')).toContain('<w:i/>');
    expect(style(out.styles, 'Heading2')).toContain('FF0000');
  });

  it('a style the draft added and used, while Main changed another: it is defined', async () => {
    const out = await merged(
      base,
      await change(base, { 'word/styles.xml': inStyle('Heading1', '<w:i/>') }),
      await change(base, {
        'word/styles.xml': (xml) =>
          xml.replace(
            '</w:styles>',
            '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Clause"><w:name w:val="Clause"/><w:basedOn w:val="Normal"/><w:rPr><w:b/></w:rPr></w:style></w:styles>',
          ),
        'word/document.xml': (xml) =>
          xml.replace(
            /<w:p( [^>]*)?>(?!<w:pPr>)/,
            (p) => `${p}<w:pPr><w:pStyle w:val="Clause"/></w:pPr>`,
          ),
      }),
    );
    expect(out.lost).toEqual([]);
    expect(style(out.styles, 'Clause')).toContain('<w:b/>');
    expect(out.body).toContain('w:val="Clause"');
    expect(style(out.styles, 'Heading1')).toContain('<w:i/>');
  });

  it('a style both changed differently: Main’s, and the draft’s named', async () => {
    const out = await merged(
      base,
      await change(base, { 'word/styles.xml': inStyle('Heading1', '<w:i/>') }),
      await change(base, { 'word/styles.xml': inStyle('Heading1', '<w:u w:val="single"/>') }),
    );
    expect(style(out.styles, 'Heading1')).toContain('<w:i/>');
    expect(style(out.styles, 'Heading1')).not.toContain('<w:u ');
    expect(out.lost).toEqual([
      'The draft’s change to the style “Heading1”, which Main also changed: Main’s is kept (word/styles.xml).',
    ]);
  });
});

const num = (id: number, abstract: number) =>
  `<w:num w:numId="${id}"><w:abstractNumId w:val="${abstract}"/></w:num>`;

const restart = (id: number) => (xml: string) =>
  xml.replace(
    new RegExp(`(<w:num w:numId="${id}">[\\s\\S]*?)</w:num>`),
    '$1<w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride></w:num>',
  );

const addNum = (id: number, abstract: number) => (xml: string) =>
  xml.replace('</w:numbering>', `${num(id, abstract)}</w:numbering>`);

/** A list format `id` of one level numbered in `kind`, put before the first list. */
const format = (id: number, kind: string) => (xml: string) =>
  xml.replace(
    '<w:num ',
    `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${kind}"/><w:lvlText w:val="%1)"/></w:lvl></w:abstractNum><w:num `,
  );

/** Both changes that add list 90 of format 60, numbered in `kind`, used by a paragraph `word`. */
const adds = (kind: string, word: string) => ({
  'word/numbering.xml': (xml: string) => addNum(90, 60)(format(60, kind)(xml)),
  'word/document.xml': inList(90, word),
});

describe('lists changed on both sides', () => {
  const base = fixture('ComplexNumberedLists.docx');
  it('a list each changed: both changes are in the merged document', async () => {
    const out = await merged(
      base,
      await change(base, { 'word/numbering.xml': restart(1) }),
      await change(base, { 'word/numbering.xml': restart(2) }),
    );
    expect(out.lost).toEqual([]);
    expect(out.numbering).toMatch(/<w:num w:numId="1">((?!<\/w:num>)[\s\S])*startOverride/);
    expect(out.numbering).toMatch(/<w:num w:numId="2">((?!<\/w:num>)[\s\S])*startOverride/);
  });

  it('a list each added under one number, each used: the draft’s renumbered with its paragraphs', async () => {
    const out = await merged(
      base,
      await change(base, {
        'word/numbering.xml': addNum(90, 0),
        'word/document.xml': inList(90, 'MAIN'),
      }),
      await change(base, {
        'word/numbering.xml': addNum(90, 1),
        'word/document.xml': inList(90, 'DRAFT'),
      }),
    );
    expect(out.lost).toEqual([]);
    expect(out.numbering).toContain(num(90, 0));
    expect(out.numbering).toContain(num(91, 1));
    expect(listOf(out.body, 'MAIN')).toBe('90');
    expect(listOf(out.body, 'DRAFT')).toBe('91');
  });

  it('a list and its format each added under one number: both renumbered in the draft', async () => {
    const out = await merged(
      base,
      await change(base, adds('lowerLetter', 'MAIN')),
      await change(base, adds('upperRoman', 'DRAFT')),
    );
    expect(out.lost).toEqual([]);
    expect(out.numbering).toMatch(/w:abstractNumId="60">((?!<\/w:abstractNum>)[\s\S])*lowerLetter/);
    expect(out.numbering).toMatch(/w:abstractNumId="61">((?!<\/w:abstractNum>)[\s\S])*upperRoman/);
    expect(out.numbering).toContain(num(91, 61));
    // every list format comes before the first list, as the schema orders them
    expect(out.numbering.lastIndexOf('<w:abstractNum ')).toBeLessThan(
      out.numbering.indexOf('<w:num '),
    );
    expect(listOf(out.body, 'DRAFT')).toBe('91');
  });
});

const one = (i: number, extra = ''): string =>
  `<w:style w:type="paragraph" w:customStyle="1" w:styleId="S${i}"><w:name w:val="Style ${i}"/><w:rPr>${extra}<w:sz w:val="22"/></w:rPr></w:style>`;

/** The body with a paragraph in list `id` saying "<word> item" added at its end. */
const inList = (id: number, word: string) => (xml: string) =>
  xml.replace(
    '<w:sectPr',
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${id}"/></w:numPr></w:pPr><w:r><w:t>${word} item</w:t></w:r></w:p><w:sectPr`,
  );
/** The list number of the paragraph saying "<word> item". */
const listOf = (body: string, word: string): string | undefined =>
  new RegExp(`<w:numId w:val="(\\d+)"/>(?:(?!</w:p>)[\\s\\S])*?<w:t>${word} item</w:t>`).exec(
    body,
  )?.[1];

describe('use beats deletion', () => {
  const base = fixture('ComplexNumberedLists.docx');

  it('Main removes a style and its uses; the draft adds a paragraph in it: it stays defined', async () => {
    const out = await merged(
      base,
      await change(base, {
        'word/styles.xml': (xml) =>
          xml.replace(/<w:style [^>]*w:styleId="ListParagraph">[\s\S]*?<\/w:style>/, ''),
        'word/document.xml': (xml) => xml.replace(/<w:pStyle w:val="ListParagraph"\/>/g, ''),
      }),
      await change(base, {
        'word/document.xml': (xml) =>
          xml.replace(
            '<w:sectPr',
            '<w:p><w:pPr><w:pStyle w:val="ListParagraph"/></w:pPr><w:r><w:t>DRAFT item</w:t></w:r></w:p><w:sectPr',
          ),
      }),
    );
    expect(out.lost).toEqual([]);
    expect(style(out.styles, 'ListParagraph')).not.toBe('');
    expect(out.body).toContain('<w:pStyle w:val="ListParagraph"/>');
  });

  it('Main removes a list; the draft adds a paragraph in it: it stays defined, with its format', async () => {
    const out = await merged(
      base,
      await change(base, {
        'word/numbering.xml': (xml) => xml.replace(/<w:num w:numId="6">[\s\S]*?<\/w:num>/, ''),
        'word/document.xml': (xml) => xml.replace(/<w:numId w:val="6"\/>/g, '<w:numId w:val="1"/>'),
      }),
      await change(base, { 'word/document.xml': inList(6, 'DRAFT') }),
    );
    expect(out.lost).toEqual([]);
    expect(out.numbering).toMatch(/<w:num w:numId="6">/);
    expect(listOf(out.body, 'DRAFT')).toBe('6');
  });

  it.each([
    ['The draft', false],
    ['Main', true],
  ] as const)(
    '%s removes a style its own document still uses: it stays defined, and the removal is named',
    async (who, byMain) => {
      const removed = await change(base, {
        'word/styles.xml': (xml) =>
          xml.replace(/<w:style [^>]*w:styleId="ListParagraph">[\s\S]*?<\/w:style>/, ''),
      });
      const out = byMain ? await merged(base, removed, base) : await merged(base, base, removed);
      expect(style(out.styles, 'ListParagraph')).not.toBe('');
      expect(out.lost).toEqual([
        `${who}’s removal of the style “ListParagraph” is not in the merged document: its own document still uses it, so it stays defined.`,
      ]);
    },
  );

  // a fault counts only when none of the three had it: a document that came in with a paragraph
  // in a style or a list it does not define merges, and the reference is carried as it was
  it('a document that arrives with a dangling style and list merges, the references kept', async () => {
    const dangling = await change(base, {
      'word/document.xml': (xml) =>
        xml.replace(
          '<w:sectPr',
          '<w:p><w:pPr><w:pStyle w:val="NoSuchStyle"/></w:pPr><w:r><w:t>DANGLING style</w:t></w:r></w:p>' +
            '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="99"/></w:numPr></w:pPr><w:r><w:t>DANGLING item</w:t></w:r></w:p><w:sectPr',
        ),
    });
    const { validatePackage } = await import('../../src/engine/common/validate');
    const { readDocument } = await import('../../src/engine/docx/parse');
    expect(
      validatePackage(readDocument(dangling, DEFAULT_LIMITS)).map((problem) => problem.message),
    ).toEqual(
      expect.arrayContaining([
        'the style “NoSuchStyle” it uses is not defined',
        'the list numbered 99 it uses is not defined',
      ]),
    );
    const out = await merged(
      dangling,
      // Main inserts a paragraph at the top, so every paragraph after it moves
      await change(dangling, {
        'word/document.xml': (xml) =>
          xml.replace(/(<w:body>)/, '$1<w:p><w:r><w:t>MAIN first</w:t></w:r></w:p>'),
      }),
      await change(dangling, { 'word/document.xml': inList(6, 'DRAFT') }),
    );
    expect(out.lost).toEqual([]);
    expect(out.body).toContain('MAIN first');
    expect(listOf(out.body, 'DRAFT')).toBe('6');
    expect(out.body).toContain('<w:pStyle w:val="NoSuchStyle"/>');
    expect(listOf(out.body, 'DANGLING')).toBe('99');
    expect(style(out.styles, 'NoSuchStyle')).toBe('');
    expect(out.numbering).not.toMatch(/<w:num w:numId="99">/);
  });

  it('a style used and not defined, new to the written file, is a fault', async () => {
    const { validatePackage } = await import('../../src/engine/common/validate');
    const { readDocument } = await import('../../src/engine/docx/parse');
    const without = await change(base, {
      'word/styles.xml': (xml) =>
        xml.replace(/<w:style [^>]*w:styleId="ListParagraph">[\s\S]*?<\/w:style>/, ''),
      'word/numbering.xml': (xml) => xml.replace(/<w:num w:numId="6">[\s\S]*?<\/w:num>/, ''),
    });
    const messages = (bytes: Buffer) =>
      validatePackage(readDocument(bytes, DEFAULT_LIMITS)).map((problem) => problem.message);
    expect(messages(base)).toEqual([]);
    expect(messages(without)).toEqual(
      expect.arrayContaining([
        'the style “ListParagraph” it uses is not defined',
        'the list numbered 6 it uses is not defined',
      ]),
    );
  });
});

describe('the merge item by item, at size', () => {
  it('50,000 styles, thousands changed on each side: in one pass, not one per style', async () => {
    const { mergeKeyedPart } = await import('../../src/engine/docx/keyed-parts');
    const n = 50_000;
    const part = (styleOf: (i: number) => string): string =>
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${Array.from({ length: n }, (_, i) => styleOf(i)).join('')}</w:styles>`;
    const main = part((i) => one(i, i % 7 === 0 ? '<w:i/>' : ''));
    const started = cpuStart();
    const out = mergeKeyedPart('word/styles.xml', {
      base: part((i) => one(i)),
      main,
      draft: part((i) => one(i, i % 3 === 0 ? '<w:b/>' : '')),
      result: main,
    });
    // one pass takes about a second here; one replace per style took over 20
    expect(cpuMsSince(started)).toBeLessThan(10_000);
    expect(out?.carried.length).toBe(14_286);
    expect(out?.lost.length).toBe(2_381);
    expect(out?.xml).toContain(one(3, '<w:b/>'));
    expect(out?.xml).toContain(one(7, '<w:i/>'));
  });
});
