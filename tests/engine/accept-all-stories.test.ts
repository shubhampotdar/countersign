/**
 * Beyond the body (fifth review, guard E): the independent accept-all reader
 * (builders/accept-all.ts) also reads headers, footers, footnotes, endnotes
 * and comments. Held against the model's headers, footers and notes for the
 * real documents and for generated tracked changes in each; and, as the
 * engine does not model comments, a merge and a redline of the real
 * documents with comments keep every comment's text, and every header's,
 * footer's and note's, as Main had them.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join, posix } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import { redlineDocx } from '../../src/engine/docx/redline';
import {
  acceptAllBlocks,
  acceptAllComments,
  acceptAllNotes,
  acceptAllStory,
} from './builders/accept-all';
import { docWithItems } from './builders/doc-items';
import { isKind } from '../../src/engine/common/file-kinds';

const REAL = join(__dirname, '../fixtures/real/docx');
const FILES = readdirSync(REAL).filter((name) => isKind(name, 'docx'));
const D = 'w:id="9" w:author="Ann" w:date="2026-01-01T00:00:00Z"';

/** The main part's relationships, id to part path, read with a pattern of their own. */
async function targets(zip: JSZip): Promise<Map<string, { type: string; path: string }>> {
  const rels = (await zip.file('word/_rels/document.xml.rels')?.async('string')) ?? '';
  const out = new Map<string, { type: string; path: string }>();
  for (const [tag] of rels.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = /\bId="([^"]*)"/.exec(tag)?.[1] ?? '';
    const target = /\bTarget="([^"]*)"/.exec(tag)?.[1] ?? '';
    const type = /\bType="[^"]*\/([^"/]*)"/.exec(tag)?.[1] ?? '';
    if (/TargetMode="External"/.test(tag)) continue;
    const path = target.startsWith('/') ? target.slice(1) : posix.normalize(`word/${target}`);
    out.set(id, { type, path });
  }
  return out;
}

const partOf = async (zip: JSZip, path: string): Promise<string> =>
  (await zip.file(path)?.async('string')) ?? '';

/** Every story's accepted text by the independent reader: headers, footers, notes, comments, body. */
async function stories(file: Buffer): Promise<Record<string, string>> {
  const zip = await JSZip.loadAsync(file);
  const out: Record<string, string> = {};
  for (const { type, path } of (await targets(zip)).values()) {
    const xml = await partOf(zip, path);
    if (type === 'header' || type === 'footer') out[path] = acceptAllStory(xml);
    if (type === 'footnotes' || type === 'endnotes')
      for (const [id, text] of acceptAllNotes(xml, type === 'footnotes' ? 'footnote' : 'endnote'))
        out[`${type}:${id}`] = text;
    if (type === 'comments')
      for (const [id, text] of acceptAllComments(xml)) out[`comment:${id}`] = text;
  }
  out.body = acceptAllBlocks(await partOf(zip, 'word/document.xml')).join('\n');
  return out;
}

/** The model's headers, footers and notes against the reader's, part by part and note by note. */
async function agree(file: Buffer): Promise<number> {
  const zip = await JSZip.loadAsync(file);
  const rels = await targets(zip);
  const model = await parseDocx(file);
  let compared = 0;
  for (const item of model.headersFooters ?? []) {
    const path = rels.get(item.rel)?.path ?? '';
    expect(item.text, item.label).toBe(acceptAllStory(await partOf(zip, path)));
    compared++;
  }
  const notesPath = (kind: string) =>
    [...rels.values()].find((rel) => rel.type === `${kind}s`)?.path ?? '';
  for (const note of model.notes ?? []) {
    const xml = await partOf(zip, notesPath(note.kind));
    expect(note.text, `${note.kind} ${note.id}`).toBe(acceptAllNotes(xml, note.kind).get(note.id));
    compared++;
  }
  return compared;
}

/** A document from docWithItems whose header, footer and footnotes part are rewritten raw. */
async function tracked(parts: Record<string, (xml: string) => string>): Promise<Buffer> {
  const zip = await JSZip.loadAsync(
    docWithItems({
      paragraphs: [{ text: 'Body', notes: ['note'] }],
      header: 'HEADER',
      footer: 'FOOTER',
    }),
  );
  for (const [path, change] of Object.entries(parts))
    zip.file(path, change(await partOf(zip, path)));
  return zip.generateAsync({ type: 'nodebuffer' });
}

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const del = (text: string) =>
  `<w:del ${D}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
const ins = (text: string) => `<w:ins ${D}>${run(text)}</w:ins>`;

describe('headers, footers and notes: the reader and the model', () => {
  it.each(FILES)('agree on the real document %s', async (name) => {
    await agree(readFileSync(join(REAL, name)));
  });

  it('read every header, footer and note of the real documents that have them', async () => {
    let compared = 0;
    for (const name of FILES) compared += await agree(readFileSync(join(REAL, name)));
    // 6 documents: 15 headers and footers, and 1 note referenced from a body
    expect(compared).toBe(16);
  });

  it('agree on tracked changes in a header, a footer and a footnote', async () => {
    const file = await tracked({
      'word/header1.xml': (xml) =>
        xml.replace(run('HEADER'), run('Draft ') + del('one') + ins('two')),
      // a footer whose first paragraph's mark is deleted: joins the next
      'word/footer1.xml': (xml) =>
        xml.replace(
          `<w:p>${run('FOOTER')}</w:p>`,
          `<w:p><w:pPr><w:rPr><w:del ${D}/></w:rPr></w:pPr>${run('Page ')}${del('of')}</w:p><w:p>${del('the ')}${run('end')}</w:p>`,
        ),
      'word/footnotes.xml': (xml) => xml.replace(run(' note'), run(' kept ') + del('gone')),
    });
    expect(await stories(file)).toEqual({
      'word/header1.xml': 'Draft two',
      'word/footer1.xml': 'Page end',
      'footnotes:-1': '',
      'footnotes:0': '',
      'footnotes:1': 'kept',
      body: 'Body',
    });
    expect(await agree(file)).toBe(3);
  });

  it('reads a comment with its tracked changes accepted', () => {
    const xml = `<w:comments xmlns:w="w"><w:comment ${D.replace('w:id="9"', 'w:id="4"')}><w:p>${run('Check ')}${del('this')}${ins('that')}</w:p><w:p>${run('again')}</w:p></w:comment></w:comments>`;
    expect(acceptAllComments(xml)).toEqual(new Map([['4', 'Check that\nagain']]));
  });
});

/** The document with " (edited)" after the body's last text. */
async function edited(file: Buffer): Promise<Buffer> {
  const zip = await JSZip.loadAsync(file);
  const xml = await partOf(zip, 'word/document.xml');
  const at = xml.lastIndexOf('</w:t>');
  zip.file('word/document.xml', `${xml.slice(0, at)} (edited)${xml.slice(at)}`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

const WITH_COMMENTS = ['testComment.docx', 'WordWithAttachments.docx'];

describe('comments, which the engine does not model, and the other stories', () => {
  it.each(WITH_COMMENTS)('%s holds comments the reader reads', async (name) => {
    const all = await stories(readFileSync(join(REAL, name)));
    const comments = Object.entries(all).filter(
      ([key, text]) => key.startsWith('comment:') && text,
    );
    expect(comments.length).toBeGreaterThan(0);
  });

  it.each(WITH_COMMENTS)(
    'a merge of %s with an edited draft keeps every story as Main had it, the body edited',
    async (name) => {
      const main = readFileSync(join(REAL, name));
      const draft = await edited(main);
      const [b, m, d] = await Promise.all([main, main, draft].map((f) => parseDocx(f)));
      const merged = docxEngine.merge(b, m, d, {});
      const out = await merged.write({ base: main, main, branch: draft });
      const { body, ...rest } = await stories(out.buffer);
      const { body: mainBody, ...mainRest } = await stories(main);
      expect(rest).toEqual(mainRest);
      expect(body).toBe((await stories(draft)).body);
      expect(body).not.toBe(mainBody);
    },
  );

  it.each(WITH_COMMENTS)(
    'a redline of %s to its edited draft keeps every story but the body as Main had it',
    async (name) => {
      const main = readFileSync(join(REAL, name));
      const draft = await edited(main);
      const out = await redlineDocx(main, draft, 'Test', new Date('2026-12-10T00:00:00Z'));
      const { body, ...rest } = await stories(out);
      const { body: _mainBody, ...mainRest } = await stories(main);
      expect(rest).toEqual(mainRest);
      expect(body).toBe((await stories(draft)).body);
    },
  );
});
