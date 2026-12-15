/**
 * Who wrote a note goes with its text (eleventh review, should 3): a note
 * the draft adds keeps its author in the merged file, beside Main's notes
 * and their authors, where it was written with no author before.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { itemWorkbook, type ItemSheet } from './builders/items';

const ROWS = [
  ['Item', 'Amt'],
  ['a', 1],
  ['b', 2],
  ['c', 3],
];

const book = (sheet: Partial<ItemSheet> = {}): Buffer =>
  itemWorkbook({
    sheets: [
      { name: 'S', rows: ROWS, ...sheet },
      { name: 'Out', rows: [['x']] },
    ],
  });

/** The book with its notes' author renamed. */
async function byAuthor(bytes: Buffer, author: string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(bytes);
  for (const name of Object.keys(zip.files).filter((path) => /comments\d*\.xml$/.test(path))) {
    const xml = (await zip.file(name)?.async('string')) ?? '';
    zip.file(name, xml.replace(/<author>[^<]*<\/author>/, `<author>${author}</author>`));
  }
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** Each note of the merged file's first sheet as "ref author: text". */
async function notesOf(bytes: Buffer): Promise<string[]> {
  const zip = await JSZip.loadAsync(bytes);
  const name = Object.keys(zip.files).find((path) => /comments\d*\.xml$/.test(path));
  const xml = (name && (await zip.file(name)?.async('string'))) || '';
  const authors = [...xml.matchAll(/<author>([^<]*)<\/author>/g)].map((m) => m[1]);
  return [...xml.matchAll(/<comment ref="([^"]+)" authorId="(\d+)"[^]*?<\/comment>/g)].map(
    (m) => `${m[1]} ${authors[Number(m[2])]}: ${m[0].replace(/<[^>]+>/g, '')}`,
  );
}

async function merged(base: Buffer, main: Buffer, draft: Buffer) {
  const [b, m, d] = await Promise.all([base, main, draft].map((bytes) => xlsxEngine.parse(bytes)));
  const result = xlsxEngine.merge(b, m, d, {});
  expect(result.conflicts).toEqual([]);
  return result.write({ base, main, branch: draft });
}

describe('a note the draft adds', () => {
  it('keeps its author, while Main inserts a row above it', async () => {
    const base = book();
    const main = book({ rows: [['Title'], ...ROWS] });
    const draft = book({ notes: { B3: 'check this figure' } });
    const written = await merged(base, main, draft);
    expect(await notesOf(written.buffer)).toEqual(['B4 Tester: check this figure']);
  });

  it('keeps its author beside Main’s note by another', async () => {
    const base = book();
    const main = await byAuthor(book({ notes: { A2: 'from Main' } }), 'Ana');
    const draft = book({ notes: { B3: 'from the draft' } });
    const written = await merged(base, main, draft);
    expect((await notesOf(written.buffer)).toSorted()).toEqual([
      'A2 Ana: from Main',
      'B3 Tester: from the draft',
    ]);
  });
});
