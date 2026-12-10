/**
 * Styles and lists changed on both sides are merged item by item: a style by
 * its id, a list by its number (review 7, S7). Before, the draft's whole
 * part was dropped when Main had changed any of it, and a style the draft
 * added and used was left undefined.
 */
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';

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

  it('a list each added under one number: Main’s, and the draft’s named', async () => {
    const out = await merged(
      base,
      await change(base, { 'word/numbering.xml': addNum(90, 0) }),
      await change(base, { 'word/numbering.xml': addNum(90, 1) }),
    );
    expect(out.numbering).toContain(num(90, 0));
    expect(out.numbering).not.toContain(num(90, 1));
    expect(out.lost).toEqual([
      'The draft added the list numbered 90, and Main added another under that number: Main’s is kept, and the draft’s paragraphs in it show Main’s (word/numbering.xml).',
    ]);
  });
});

const one = (i: number, extra = ''): string =>
  `<w:style w:type="paragraph" w:customStyle="1" w:styleId="S${i}"><w:name w:val="Style ${i}"/><w:rPr>${extra}<w:sz w:val="22"/></w:rPr></w:style>`;

describe('the merge item by item, at size', () => {
  it('50,000 styles, thousands changed on each side: in one pass, not one per style', async () => {
    const { mergeKeyedPart } = await import('../../src/engine/docx/keyed-parts');
    const n = 50_000;
    const part = (styleOf: (i: number) => string): string =>
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${Array.from({ length: n }, (_, i) => styleOf(i)).join('')}</w:styles>`;
    const main = part((i) => one(i, i % 7 === 0 ? '<w:i/>' : ''));
    const started = performance.now();
    const out = mergeKeyedPart('word/styles.xml', {
      base: part((i) => one(i)),
      main,
      draft: part((i) => one(i, i % 3 === 0 ? '<w:b/>' : '')),
      result: main,
    });
    // one pass takes about a second here; one replace per style took over 20
    expect(performance.now() - started).toBeLessThan(10_000);
    expect(out?.carried.length).toBe(14_286);
    expect(out?.lost.length).toBe(2_381);
    expect(out?.xml).toContain(one(3, '<w:b/>'));
    expect(out?.xml).toContain(one(7, '<w:i/>'));
  });
});
