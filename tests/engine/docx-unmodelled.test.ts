/**
 * What a document holds beyond the text the engine models (style
 * definitions, settings, properties, custom XML) is merged three ways part
 * by part (sixth review, should 9): the draft's change reaches the merged
 * document, or is named in `lost`.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import { isKind } from '../../src/engine/common/file-kinds';

const FOLDER = join(__dirname, '../fixtures/real/docx');
const sample = readFileSync(join(FOLDER, 'SampleDoc.docx'));

async function changed(
  bytes: Buffer,
  changes: Record<string, (text: string) => string>,
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(bytes);
  for (const [name, change] of Object.entries(changes)) {
    const text = (await zip.file(name)?.async('string')) ?? '';
    zip.file(name, change(text));
  }
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

async function merged(base: Buffer, main: Buffer, draft: Buffer) {
  const [b, m, d] = await Promise.all([parseDocx(base), parseDocx(main), parseDocx(draft)]);
  const result = docxEngine.merge(b, m, d, {});
  expect(result.unresolved).toEqual([]);
  const out = await result.write({ base, main, branch: draft });
  const zip = await JSZip.loadAsync(out.buffer);
  return {
    lost: out.lost ?? [],
    check: result.selfCheck(await parseDocx(out.buffer)),
    part: async (name: string) => (await zip.file(name)?.async('string')) ?? '',
  };
}

/** Main's edit: a word added to the first text of eight letters or more. */
async function mainEdit(bytes: Buffer): Promise<Buffer> {
  const document =
    (await (await JSZip.loadAsync(bytes)).file('word/document.xml')?.async('string')) ?? '';
  const first = /<w:t(?: [^>]*)?>([^<]{8,})<\/w:t>/.exec(document)?.[1] ?? '';
  return changed(bytes, {
    'word/document.xml': (text) => text.replace(`>${first}<`, `>${first} MAIN<`),
  });
}

const RED_NORMAL = (text: string): string =>
  text.replace(
    /(<w:style [^>]*w:styleId="Normal"[^>]*>)(<w:name w:val="Normal"\/>)/,
    '$1$2<w:rPr><w:color w:val="FF0000"/></w:rPr>',
  );
const PROTECTED = (text: string): string =>
  text.replace(
    /(<w:settings[^>]*>)/,
    '$1<w:documentProtection w:edit="readOnly" w:enforcement="1"/><w:trackRevisions/>',
  );

describe('a document’s styles, settings and properties', () => {
  it('the draft’s style definitions and settings reach the merged document', async () => {
    const draft = await changed(sample, {
      'word/styles.xml': RED_NORMAL,
      'word/settings.xml': PROTECTED,
    });
    const { lost, check, part } = await merged(sample, await mainEdit(sample), draft);
    expect(lost).toEqual([]);
    expect(check.ok).toBe(true);
    expect(await part('word/styles.xml')).toMatch(/w:styleId="Normal"[\s\S]*?FF0000/);
    expect(await part('word/settings.xml')).toContain('documentProtection');
    expect(await part('word/settings.xml')).toContain('trackRevisions');
    expect(await part('word/document.xml')).toContain(' MAIN<');
  });

  it('a part both changed, differently, is named, Main’s kept', async () => {
    const main = await changed(await mainEdit(sample), {
      'word/settings.xml': (text) => text.replace(/(<w:settings[^>]*>)/, '$1<w:trackRevisions/>'),
    });
    const draft = await changed(sample, { 'word/settings.xml': PROTECTED });
    const { lost, part } = await merged(sample, main, draft);
    expect(lost.join('\n')).toMatch(/document settings.*Main also changed/);
    expect(await part('word/settings.xml')).not.toContain('documentProtection');
  });

  it('the draft’s title and custom XML reach it', async () => {
    const draft = await changed(sample, {
      'docProps/core.xml': (text) =>
        text.includes('<dc:title>')
          ? text.replace(/<dc:title>[^<]*<\/dc:title>/, '<dc:title>Lease v2</dc:title>')
          : text.replace(
              '</cp:coreProperties>',
              '<dc:title>Lease v2</dc:title></cp:coreProperties>',
            ),
      'customXml/item1.xml': (text) => text.replace('<b:Sources', '<b:Sources Version="2"'),
    });
    const { lost, part } = await merged(sample, await mainEdit(sample), draft);
    expect(lost).toEqual([]);
    expect(await part('docProps/core.xml')).toContain('Lease v2');
    expect(await part('customXml/item1.xml')).toContain('Version="2"');
  });

  it('a bookmark the draft named, in a paragraph it did not otherwise change, is named', async () => {
    const bytes = readFileSync(join(FOLDER, 'FieldCodes.docx'));
    // the file holds only Word's own _GoBack; the draft turns it into a bookmark a field could use
    const draft = await changed(bytes, {
      'word/document.xml': (text) => {
        const next = text.replace('w:name="_GoBack"', 'w:name="Total"');
        if (next === text) throw new Error('no _GoBack bookmark');
        return next;
      },
    });
    const { lost } = await merged(bytes, await mainEdit(bytes), draft);
    expect(lost.join('\n')).toMatch(/bookmarks/);
  });

  it('the draft’s change to a comment’s words is carried, comment by comment (comments-merge.ts)', async () => {
    const bytes = readFileSync(join(FOLDER, 'testComment.docx'));
    const draft = await changed(bytes, {
      'word/comments.xml': (text) => text.replace(/(<w:t[^>]*>)([^<]+)/, '$1$2 (edited)'),
    });
    const { lost, part } = await merged(bytes, await mainEdit(bytes), draft);
    expect(lost).toEqual([]);
    expect(await part('word/comments.xml')).toContain('(edited)');
  });

  it.each(readdirSync(FOLDER).filter((name) => isKind(name, 'docx')))(
    '%s saved again unchanged by the draft: nothing is named',
    async (name) => {
      const bytes = readFileSync(join(FOLDER, name));
      // the draft is the same document written out again: a save is not a change
      const draft = await changed(bytes, {});
      const { lost } = await merged(bytes, await mainEdit(bytes), draft);
      expect(lost).toEqual([]);
    },
  );
});
