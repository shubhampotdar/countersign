import { describe, expect, it } from 'vitest';
import { Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';
import JSZip from 'jszip';
import { parseDocx } from '../src/engine/docx/parse';
import { diffDocs } from '../src/engine/docx/diff';
import { mergeDocs } from '../src/engine/docx/merge';
import { applyParagraphEdits, writeMergedDocx } from '../src/engine/docx/write';
import { redlineDocx } from '../src/engine/docx/redline';

async function makeDocx(paras: Array<[string, 'h' | 'p']>): Promise<Buffer> {
  const doc = new Document({
    sections: [{
      children: paras.map(([t, k]) => (k === 'h'
        ? new Paragraph({ text: t, heading: HeadingLevel.HEADING_1 })
        : new Paragraph({ children: [new TextRun({ text: t, bold: t.startsWith('Rent') })] }))),
    }],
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

const edit = async (buf: Buffer, prefix: string, from: string, to: string) => {
  const m = await parseDocx(buf);
  const index = m.blocks.findIndex((b) => b.text.startsWith(prefix));
  return applyParagraphEdits(buf, [{ index, text: m.blocks[index].text.replace(from, to) }]);
};
const remove = async (buf: Buffer, prefix: string) => {
  const m = await parseDocx(buf);
  return applyParagraphEdits(buf, [{ index: m.blocks.findIndex((b) => b.text.startsWith(prefix)), text: '', op: 'delete' }]);
};

describe('document diff', () => {
  it('aligns paragraphs and diffs at word level', async () => {
    const base = await makeDocx(BASE);
    let after = await edit(base, 'Rent is', 'three percent (3%)', 'three and one-half percent (3.5%)');
    const m = await parseDocx(after);
    after = await applyParagraphEdits(after, [{ index: m.blocks.findIndex((b) => b.text.startsWith('Tenant shall use')), text: 'Signage. Tenant may install one sign at the suite entrance.', op: 'insertAfter' }]);
    const d = diffDocs(await parseDocx(base), await parseDocx(after));
    expect(d.counts).toMatchObject({ modified: 1, inserted: 1, deleted: 0 });
    const mod = d.blocks.find((b) => b.status === 'modified')!;
    expect(mod.section).toBe('2. Rent');
    // only the words that changed are marked; 'three' and 'percent' stay as they were
    expect(mod.segments.filter((s) => s.op === 'del').map((s) => s.text.trim())).toEqual(['(3%)']);
    expect(mod.segments.filter((s) => s.op === 'ins').map((s) => s.text.trim())).toEqual(['and one-half', '(3.5%)']);
    expect(d.summary).toMatch(/^1 paragraph changed, 1 added \(\+13 \/ −1 words\)$/);
  });
});

describe('document three-way merge', () => {
  it('merges non-overlapping paragraph changes and writes a real .docx that keeps formatting', async () => {
    const base = await makeDocx(BASE);
    const main = await edit(base, 'Rent is', '$52.00', '$53.00');
    const branch = await edit(base, 'Tenant shall use', 'a dental practice', 'a dental practice and related offices');
    const r = mergeDocs(await parseDocx(base), await parseDocx(main), await parseDocx(branch));
    expect(r.conflicts).toEqual([]);
    const out = await writeMergedDocx(r.origins, { base, main, branch });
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
    expect(await zip.file('word/document.xml')!.async('string')).toContain('w:sectPr');
  });

  it('reports a paragraph changed on both sides and applies a typed resolution', async () => {
    const base = await makeDocx(BASE);
    const main = await edit(base, 'The term begins', 'begins on January 1, 2027', 'begins on the later of January 1, 2027 and delivery');
    const branch = await edit(base, 'The term begins', 'December 31, 2031', 'December 31, 2036');
    const B = await parseDocx(base), M = await parseDocx(main), T = await parseDocx(branch);
    const r = mergeDocs(B, M, T);
    expect(r.conflicts).toHaveLength(1);
    expect(r.conflicts[0]).toMatchObject({ kind: 'paragraph', label: '1. Term' });
    expect(r.unresolved).toHaveLength(1);
    const typed = 'The term begins on the later of January 1, 2027 and delivery and ends on December 31, 2036.';
    const r2 = mergeDocs(B, M, T, { [r.conflicts[0].id]: `custom:${typed}` });
    expect(r2.unresolved).toHaveLength(0);
    const out = await parseDocx(await writeMergedDocx(r2.origins, { base, main, branch }));
    expect(out.blocks[1].text).toBe(typed);
    const r3 = mergeDocs(B, M, T, { [r.conflicts[0].id]: 'branch' });
    expect(r3.model.blocks[1].text).toContain('2036');
  });

  it('reports delete-versus-edit for a paragraph', async () => {
    const base = await makeDocx(BASE);
    const main = await remove(base, 'Early access');
    const branch = await edit(base, 'Early access', 'thirty (30)', 'forty-five (45)');
    const B = await parseDocx(base), M = await parseDocx(main), T = await parseDocx(branch);
    const r = mergeDocs(B, M, T);
    expect(r.conflicts.map((c) => c.kind)).toEqual(['paragraph-delete-edit']);
    expect(mergeDocs(B, M, T, { [r.conflicts[0].id]: 'delete' }).model.blocks.some((b) => b.text.startsWith('Early access'))).toBe(false);
    expect(mergeDocs(B, M, T, { [r.conflicts[0].id]: 'keep' }).model.blocks.find((b) => b.text.startsWith('Early access'))!.text).toContain('forty-five');
  });
});

describe('tracked-changes export', () => {
  /** Simulate Word's "reject all changes": drop insertions, turn deletions back into text. */
  async function rejectAll(buf: Buffer): Promise<Buffer> {
    const zip = await JSZip.loadAsync(buf);
    let xml = await zip.file('word/document.xml')!.async('string');
    xml = xml.replace(/<w:p\b[^>]*>(?:(?!<\/w:p>)[\s\S])*?<w:rPr><w:ins [^>]*\/><\/w:rPr>[\s\S]*?<\/w:p>/g, ''); // inserted paragraphs
    xml = xml.replace(/<w:ins\b[^>]*>[\s\S]*?<\/w:ins>/g, '').replace(/<w:ins\b[^>]*\/>/g, '');
    xml = xml.replace(/<w:del\b[^>]*\/>/g, '').replace(/<w:del\b[^>]*>([\s\S]*?)<\/w:del>/g, '$1').replace(/w:delText/g, 'w:t');
    zip.file('word/document.xml', xml);
    return zip.generateAsync({ type: 'nodebuffer' });
  }

  it('writes real w:ins / w:del revisions: accept-all gives the draft, reject-all gives the starting point', async () => {
    const base = await makeDocx(BASE);
    let head = await edit(base, 'Rent is', 'three percent (3%)', 'three and one-half percent (3.5%)');
    head = await remove(head, 'Early access');
    const m = await parseDocx(head);
    head = await applyParagraphEdits(head, [{ index: m.blocks.findIndex((b) => b.text.startsWith('Tenant shall use')), text: 'Signage. Tenant may install one sign.', op: 'insertAfter' }]);
    const red = await redlineDocx(base, head, 'Marcus Chen', new Date('2026-11-26T10:00:00Z'));
    const xml = await (await JSZip.loadAsync(red)).file('word/document.xml')!.async('string');
    expect(xml).toMatch(/<w:ins w:id="\d+" w:author="Marcus Chen" w:date="2026-11-26T10:00:00Z">/);
    expect(xml).toContain('<w:delText xml:space="preserve">(3%)</w:delText>');
    const ids = [...xml.matchAll(/<w:(?:ins|del) w:id="(\d+)"/g)].map((x) => x[1]);
    expect(new Set(ids).size).toBe(ids.length);
    // accept all: our parser shows inserted text and hides deleted text
    expect((await parseDocx(red)).blocks.map((b) => b.text)).toEqual((await parseDocx(head)).blocks.map((b) => b.text));
    // reject all: back to the starting point
    expect((await parseDocx(await rejectAll(red))).blocks.map((b) => b.text)).toEqual((await parseDocx(base)).blocks.map((b) => b.text));
  });
});
