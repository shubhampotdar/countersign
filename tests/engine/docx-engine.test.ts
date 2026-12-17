import { DOMParser } from '@xmldom/xmldom';
import { Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { diffDocs } from '../../src/engine/docx/diff';
import { mergeDocs } from '../../src/engine/docx/merge';
import { parseDocx } from '../../src/engine/docx/parse';
import { redlineDocx } from '../../src/engine/docx/redline';
import { applyParagraphEdits, writeMergedDocx } from '../../src/engine/docx/write';
import { must } from '../helpers';
import { rejectAll } from './builders/revisions';

/** A .docx of headings ('h') and paragraphs ('p'); a paragraph starting "Rent" is bold. */
async function makeDocx(paras: Array<[string, 'h' | 'p']>): Promise<Buffer> {
  const doc = new Document({
    sections: [
      {
        children: paras.map(([t, k]) =>
          k === 'h'
            ? new Paragraph({ text: t, heading: HeadingLevel.HEADING_1 })
            : new Paragraph({ children: [new TextRun({ text: t, bold: t.startsWith('Rent') })] }),
        ),
      },
    ],
  });
  return Buffer.from(await Packer.toBuffer(doc));
}

const BASE: Array<[string, 'h' | 'p']> = [
  ['1. Term', 'h'],
  ['The term begins on January 1, 2027 and ends on December 31, 2031.', 'p'],
  ['Early access. Tenant may enter thirty (30) days before the Commencement Date.', 'p'],
  ['2. Rent', 'h'],
  ['Rent is $52.00 per rentable square foot, increasing three percent (3%) each year.', 'p'],
  ['3. Use', 'h'],
  ['Tenant shall use the Premises only for a dental practice.', 'p'],
];

/** Replace `from` with `to` in the paragraph starting with `prefix`. */
const edit = async (buf: Buffer, prefix: string, from: string, to: string): Promise<Buffer> => {
  const m = await parseDocx(buf);
  const index = m.blocks.findIndex((b) => b.text.startsWith(prefix));
  return applyParagraphEdits(buf, [{ index, text: m.blocks[index].text.replace(from, to) }]);
};
/** Delete the paragraph starting with `prefix`. */
const remove = async (buf: Buffer, prefix: string): Promise<Buffer> => {
  const m = await parseDocx(buf);
  return applyParagraphEdits(buf, [
    { index: m.blocks.findIndex((b) => b.text.startsWith(prefix)), text: '', op: 'delete' },
  ]);
};

const isEarlyAccess = (block: { text: string }): boolean => block.text.startsWith('Early access');

/** Insert paragraphs after the one starting with `prefix`, in the order given. */
async function insertAfter(buf: Buffer, prefix: string, texts: string[]): Promise<Buffer> {
  const m = await parseDocx(buf);
  const index = m.blocks.findIndex((b) => b.text.startsWith(prefix));
  const edits = texts.map((text) => ({ index, text, op: 'insertAfter' as const }));
  // each is inserted right after the same paragraph, pushing earlier ones down: insert the last first
  edits.reverse();
  return applyParagraphEdits(buf, edits);
}

/** The body XML of a .docx. */
async function documentXml(buf: Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(buf);
  return must(zip.file('word/document.xml'), 'word/document.xml').async('string');
}

/** A .docx with its body XML changed by `change`. */
async function withDocumentXml(buf: Buffer, change: (xml: string) => string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(buf);
  zip.file('word/document.xml', change(await documentXml(buf)));
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

describe('document diff', () => {
  it('aligns paragraphs and marks only the words that changed', async () => {
    const base = await makeDocx(BASE);
    let after = await edit(
      base,
      'Rent is',
      'three percent (3%)',
      'three and one-half percent (3.5%)',
    );
    const m = await parseDocx(after);
    after = await applyParagraphEdits(after, [
      {
        index: m.blocks.findIndex((b) => b.text.startsWith('Tenant shall use')),
        text: 'Signage. Tenant may install one sign at the suite entrance.',
        op: 'insertAfter',
      },
    ]);
    const d = diffDocs(await parseDocx(base), await parseDocx(after));
    expect(d.counts).toMatchObject({ modified: 1, inserted: 1, deleted: 0 });
    const mod = must(
      d.blocks.find((b) => b.status === 'modified'),
      'a modified paragraph',
    );
    expect(mod.section).toBe('2. Rent');
    // only the words that changed are marked; 'three' and 'percent' stay as they were
    expect(mod.segments.filter((s) => s.op === 'del').map((s) => s.text.trim())).toEqual(['(3%)']);
    expect(mod.segments.filter((s) => s.op === 'ins').map((s) => s.text.trim())).toEqual([
      'and one-half',
      '(3.5%)',
    ]);
    expect(d.summary).toMatch(/^1 paragraph changed, 1 added \(\+13 \/ −1 words\)$/);
  });
});

describe('document three-way merge', () => {
  it('merges non-overlapping paragraph changes and writes a real .docx that keeps formatting', async () => {
    const base = await makeDocx(BASE);
    const main = await edit(base, 'Rent is', '$52.00', '$53.00');
    const branch = await edit(
      base,
      'Tenant shall use',
      'a dental practice',
      'a dental practice and related offices',
    );
    const r = mergeDocs(await parseDocx(base), await parseDocx(main), await parseDocx(branch));
    expect(r.conflicts).toEqual([]);
    const out = await writeMergedDocx(r.origins, { base, main, branch }, DEFAULT_LIMITS);
    const m = await parseDocx(out);
    expect(m.blocks.map((b) => b.text)).toEqual([
      '1. Term',
      'The term begins on January 1, 2027 and ends on December 31, 2031.',
      'Early access. Tenant may enter thirty (30) days before the Commencement Date.',
      '2. Rent',
      'Rent is $53.00 per rentable square foot, increasing three percent (3%) each year.',
      '3. Use',
      'Tenant shall use the Premises only for a dental practice and related offices.',
    ]);
    expect(m.blocks[0].level).toBe(1); // heading style kept
    expect(m.blocks[4].runs?.[0].b).toBe(true); // bold run kept
    // still a valid package Word can open: content types and body present
    const zip = await JSZip.loadAsync(out);
    expect(zip.file('[Content_Types].xml')).toBeTruthy();
    expect(await documentXml(out)).toContain('w:sectPr');
  });

  it('keeps what a namespace means in a paragraph taken from the draft, where Main declares it otherwise', async () => {
    const base = await makeDocx(BASE);
    const main = await withDocumentXml(await edit(base, 'Rent is', '$52.00', '$53.00'), (xml) =>
      xml.replace('<w:document ', '<w:document xmlns:zz="urn:countersign:main" '),
    );
    const branch = await withDocumentXml(
      await edit(base, 'Tenant shall use', 'a dental practice', 'a dental practice and offices'),
      (xml) =>
        xml
          .replace('<w:document ', '<w:document xmlns:zz="urn:countersign:draft" ')
          .replace(/<w:p>(?=(?:(?!<\/w:p>).)*Tenant shall use)/, '<w:p zz:mark="1">'),
    );
    expect(await documentXml(branch)).toContain('<w:p zz:mark="1">');
    const r = mergeDocs(await parseDocx(base), await parseDocx(main), await parseDocx(branch));
    const out = await writeMergedDocx(r.origins, { base, main, branch }, DEFAULT_LIMITS);
    const doc = new DOMParser().parseFromString(await documentXml(out), 'text/xml');
    const marked = Array.from(doc.getElementsByTagName('w:p')).filter((p) =>
      p.hasAttributeNS('urn:countersign:draft', 'mark'),
    );
    expect(marked.map((p) => p.textContent)).toEqual([
      'Tenant shall use the Premises only for a dental practice and offices.',
    ]);
    expect((await parseDocx(out)).blocks[4].text).toContain('$53.00');
  });

  it('reports a paragraph changed on both sides and applies a typed resolution', async () => {
    const base = await makeDocx(BASE);
    const main = await edit(
      base,
      'The term begins',
      'begins on January 1, 2027',
      'begins on the later of January 1, 2027 and delivery',
    );
    const branch = await edit(base, 'The term begins', 'December 31, 2031', 'December 31, 2036');
    const baseModel = await parseDocx(base);
    const mainModel = await parseDocx(main);
    const branchModel = await parseDocx(branch);
    // with edits to different words combined (the default), no question: both edits kept
    const combined = mergeDocs(baseModel, mainModel, branchModel);
    expect(combined.conflicts).toHaveLength(0);
    expect(combined.model.blocks[1].text).toBe(
      'The term begins on the later of January 1, 2027 and delivery and ends on December 31, 2036.',
    );
    // with that turned off, as a workspace may, asked
    const off = { combineWords: false };
    const r = mergeDocs(baseModel, mainModel, branchModel, {}, off);
    expect(r.conflicts).toHaveLength(1);
    expect(r.conflicts[0]).toMatchObject({ kind: 'paragraph', label: '1. Term' });
    expect(r.unresolved).toHaveLength(1);
    const typed =
      'The term begins on the later of January 1, 2027 and delivery and ends on December 31, 2036.';
    const r2 = mergeDocs(
      baseModel,
      mainModel,
      branchModel,
      { [r.conflicts[0].id]: `custom:${typed}` },
      off,
    );
    expect(r2.unresolved).toHaveLength(0);
    const out = await parseDocx(
      await writeMergedDocx(r2.origins, { base, main, branch }, DEFAULT_LIMITS),
    );
    expect(out.blocks[1].text).toBe(typed);
    const r3 = mergeDocs(baseModel, mainModel, branchModel, { [r.conflicts[0].id]: 'branch' }, off);
    expect(r3.model.blocks[1].text).toContain('2036');
  });

  it('reports delete-versus-edit for a paragraph and applies either decision', async () => {
    const base = await makeDocx(BASE);
    const main = await remove(base, 'Early access');
    const branch = await edit(base, 'Early access', 'thirty (30)', 'forty-five (45)');
    const baseModel = await parseDocx(base);
    const mainModel = await parseDocx(main);
    const branchModel = await parseDocx(branch);
    const r = mergeDocs(baseModel, mainModel, branchModel);
    expect(r.conflicts.map((c) => c.kind)).toEqual(['paragraph-delete-edit']);
    const decide = (choice: string) =>
      mergeDocs(baseModel, mainModel, branchModel, { [r.conflicts[0].id]: choice }).model.blocks;
    expect(decide('delete').some(isEarlyAccess)).toBe(false);
    expect(must(decide('keep').find(isEarlyAccess), 'the kept paragraph').text).toContain(
      'forty-five',
    );
  });
});

describe('document three-way merge of insertions', () => {
  it('keeps a paragraph both sides inserted at the same place once, with Main’s insertions first', async () => {
    const base = await makeDocx(BASE);
    const signage = 'Signage. Tenant may install one sign at the suite entrance.';
    const parking = 'Parking. Tenant may use four spaces in the garage.';
    const main = await insertAfter(base, 'Tenant shall use', [signage]);
    const branch = await insertAfter(base, 'Tenant shall use', [signage, parking]);
    const r = mergeDocs(await parseDocx(base), await parseDocx(main), await parseDocx(branch));
    expect(r.conflicts).toEqual([]);
    expect(r.stats.inserted).toBe(2);
    expect(r.model.blocks.slice(-3).map((b) => b.text)).toEqual([
      'Tenant shall use the Premises only for a dental practice.',
      signage,
      parking,
    ]);
    expect(r.origins.slice(-2).map((o) => o.side)).toEqual(['main', 'branch']);
  });
});

describe('tracked-changes export', () => {
  it('writes real w:ins / w:del revisions: accept-all gives the draft, reject-all gives the starting point', async () => {
    const base = await makeDocx(BASE);
    let head = await edit(
      base,
      'Rent is',
      'three percent (3%)',
      'three and one-half percent (3.5%)',
    );
    head = await remove(head, 'Early access');
    const m = await parseDocx(head);
    head = await applyParagraphEdits(head, [
      {
        index: m.blocks.findIndex((b) => b.text.startsWith('Tenant shall use')),
        text: 'Signage. Tenant may install one sign.',
        op: 'insertAfter',
      },
    ]);
    const red = await redlineDocx(base, head, 'Marcus Chen', new Date('2026-11-26T10:00:00Z'));
    const xml = await documentXml(red);
    expect(xml).toMatch(/<w:ins w:id="\d+" w:author="Marcus Chen" w:date="2026-11-26T10:00:00Z">/);
    expect(xml).toContain('<w:delText xml:space="preserve">(3%)</w:delText>');
    const ids = [...xml.matchAll(/<w:(?:ins|del) w:id="(\d+)"/g)].map((x) => x[1]);
    expect(new Set(ids).size).toBe(ids.length);
    // accept all: our parser shows inserted text and hides deleted text
    expect((await parseDocx(red)).blocks.map((b) => b.text)).toEqual(
      (await parseDocx(head)).blocks.map((b) => b.text),
    );
    // reject all: back to the starting point
    expect((await parseDocx(await rejectAll(red))).blocks.map((b) => b.text)).toEqual(
      (await parseDocx(base)).blocks.map((b) => b.text),
    );
  });
});
