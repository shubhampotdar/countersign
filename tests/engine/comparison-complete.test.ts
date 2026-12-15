/**
 * A comparison says what differs, and says "No changes" only of two equal
 * models (review 9, item 12). The web reviewer's case: an empty column
 * inserted before an Excel table compared as "Changes 0 / No changes", the
 * grid showing the column. Its counts are derived from what it lists; an
 * inserted or deleted row or column is a change, empty or not; a table's
 * change is an item; what else the model holds and no list says is named
 * ("also different: …"). The same for documents: an empty paragraph added,
 * a paragraph only reformatted, the tracked changes a document arrived with.
 *
 * Guards (builders/comparison.ts): for every pair of real files and every
 * mutation the sweep makes of a few of them, both ways, the counts equal
 * what is listed, kind by kind, and a comparison that lists nothing is of
 * two models equal in everything the model holds. The sweep runs them over
 * every file (sweep-all.ts).
 */
import { readdirSync, readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { validatePackage } from '../../src/engine/common/validate';
import { docxEngine } from '../../src/engine/docx/engine';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import {
  documentCountFaults,
  documentDifferences,
  documentListsNothing,
  workbookCountFaults,
  workbookDifferences,
  workbookListsNothing,
} from './builders/comparison';
import { mutations } from './builders/sweep';
import { tableBook, withColumnInserted } from './builders/table-book';
import { model } from '../helpers';
import { isKind } from '../../src/engine/common/file-kinds';

const parseBook = (file: Buffer) => xlsxEngine.parse(file);
const parseDoc = (file: Buffer) => docxEngine.parse(file);

/** A document part with every tracked change accepted: deletions dropped, insertions kept as text. */
const accepted = (xml: string): string =>
  xml
    .replaceAll(/<w:(?:ins|del)\b[^>]*\/>/g, '')
    .replaceAll(/<w:del\b[^>]*>[\s\S]*?<\/w:del>/g, '')
    .replaceAll(/<w:ins\b[^>]*>|<\/w:ins>/g, '');

async function changed(file: Buffer, part: string, edit: (xml: string) => string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(file);
  zip.file(part, edit((await zip.file(part)?.async('string')) ?? ''));
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function compared(a: Buffer, b: Buffer) {
  const diff = xlsxEngine.diff(await parseBook(a), await parseBook(b));
  expect(workbookCountFaults(diff)).toEqual([]);
  return diff;
}

async function docCompared(a: Buffer, b: Buffer) {
  const diff = docxEngine.diff(await parseDoc(a), await parseDoc(b));
  expect(documentCountFaults(diff)).toEqual([]);
  return diff;
}

describe('a workbook comparison lists every change and counts what it lists', () => {
  it('the review’s case: an empty column inserted before a table is one column inserted', async () => {
    // built here: the web track's self-check files change with what the engine cannot merge
    const base = tableBook({ note: 'base' });
    const diff = await compared(base, await withColumnInserted(base, 'A'));
    expect(diff.summary).toBe('1 column inserted');
    expect(diff.counts.colsInserted).toBe(1);
    expect(diff.counts.changes).toBe(1);
    expect(diff.sheets[0].structural).toEqual([{ kind: 'col-inserted', index: 1 }]);
    // the table moved with its cells: not a change of its own
    expect(diff.tables).toEqual([]);
  });

  it('an empty row inserted and one deleted are each a change', async () => {
    const base = await model({
      S1: [
        ['r1', 1],
        ['r2', 2],
        ['r3', 3],
      ],
    });
    const inserted = await model({ S1: [['r1', 1], [], ['r2', 2], ['r3', 3]] });
    const diff = xlsxEngine.diff(base, inserted);
    expect(workbookCountFaults(diff)).toEqual([]);
    expect(diff.counts.rowsInserted).toBe(1);
    expect(diff.summary).toContain('1 row inserted');
    const back = xlsxEngine.diff(inserted, base);
    expect(workbookCountFaults(back)).toEqual([]);
    expect(back.counts.rowsDeleted).toBe(1);
  });

  it('a table widened or renamed is an item that says so', async () => {
    const base = tableBook();
    const widened = await compared(base, tableBook({ extraColumn: 'Note' }));
    expect(widened.tables).toHaveLength(1);
    expect(widened.tables?.[0]).toMatchObject({
      kind: 'table',
      change: 'changed',
      label: 'Table1',
    });
    expect(widened.tables?.[0].before).toContain('covers A1:B5');
    expect(widened.tables?.[0].after).toContain('covers A1:C5');
    expect(widened.tables?.[0].after).toContain('columns Name, Amt and Note');
    expect(widened.summary).toContain('1 table');
    expect(widened.counts.changes).toBeGreaterThanOrEqual(1);

    const renamed = await compared(
      base,
      await changed(base, 'xl/tables/table1.xml', (xml) =>
        xml
          .replace(/ name="Table1"/, ' name="Sales"')
          .replace(/ displayName="Table1"/, ' displayName="Sales"'),
      ),
    );
    expect(
      renamed.tables?.map((t) => [t.change, t.before?.split(';')[0], t.after?.split(';')[0]]),
    ).toEqual([['changed', 'named Table1', 'named Sales']]);
    expect(renamed.summary).not.toBe('No changes');
  });

  it('a table moved with an inserted column is not a table change', async () => {
    const base = tableBook();
    const moved = await compared(base, await withColumnInserted(base));
    expect(moved.tables).toEqual([]);
    expect(moved.counts.colsInserted).toBe(1);
  });

  it('column widths and merged cells no list holds are named as also different', async () => {
    const base = tableBook({ note: 'n' });
    const wider = await changed(base, 'xl/worksheets/sheet1.xml', (xml) =>
      xml.replace(
        '<sheetData>',
        '<cols><col min="5" max="5" width="30" customWidth="1"/></cols><sheetData>',
      ),
    );
    const diff = await compared(base, wider);
    expect(diff.alsoDifferent).toEqual(['column widths on “S1”']);
    expect(diff.summary).toBe('also different: column widths on “S1”');
    expect(diff.counts.changes).toBe(1);
  });
});

describe('a document comparison lists every change and counts what it lists', () => {
  const heading = readFileSync('tests/fixtures/real/docx/heading123.docx');

  it('an empty paragraph added is one added', async () => {
    const diff = await docCompared(
      heading,
      await changed(heading, 'word/document.xml', (xml) =>
        xml.replace(/<w:sectPr(?![\s\S]*<w:sectPr)/, '<w:p/><w:sectPr'),
      ),
    );
    expect(diff.counts.inserted).toBe(1);
    expect(diff.counts.changes).toBe(1);
    expect(diff.summary).toMatch(/^1 added/);
  });

  it('a bookmark added, or a run cut in two, is named as markup, the paragraph the same', async () => {
    const bookmarked = await changed(heading, 'word/document.xml', (xml) =>
      xml.replace(
        /<w:r>/,
        '<w:bookmarkStart w:id="90" w:name="Here"/><w:bookmarkEnd w:id="90"/><w:r>',
      ),
    );
    const diff = await docCompared(heading, bookmarked);
    expect(diff.blocks.every((b) => b.status === 'same')).toBe(true);
    expect(diff.alsoDifferent).toEqual([
      'the markup of 1 paragraph that reads and looks the same (bookmarks, how the text is cut into runs)',
    ]);
    expect(diff.counts.changes).toBe(1);
    // what a reader sees is the same: a redline read as accepted is not reformatted
    expect(diff.summary).not.toMatch(/changed/);
  });

  it('a paragraph only reformatted is modified, its formatting changed', async () => {
    const diff = await docCompared(
      heading,
      await changed(heading, 'word/document.xml', (xml) =>
        xml.replace(/<w:r>/, '<w:r><w:rPr><w:b/></w:rPr>'),
      ),
    );
    expect(diff.counts.modified).toBe(1);
    expect(diff.counts.changes).toBe(1);
    const block = diff.blocks.find((b) => b.status === 'modified');
    expect(block?.formatChanged).toBe(true);
    expect(block?.segments.every((s) => s.op === 'eq')).toBe(true);
  });

  it('tracked changes accepted, the text the same: named as also different', async () => {
    const tracked = readFileSync('tests/fixtures/real/docx/delins.docx');
    const diff = await docCompared(tracked, await changed(tracked, 'word/document.xml', accepted));
    expect(diff.alsoDifferent).toEqual([
      expect.stringMatching(
        /^no tracked changes \(was \d+ insertions? and \d+ deletions? tracked by “[^”]+”(, “[^”]+”)*\)$/,
      ),
    ]);
    expect(diff.summary).not.toBe('No changes');
  });
});

/** Every pair of real files of a kind, and the sweep's mutations of the first `sample`, both ways. */
async function guarded(kind: 'xlsx' | 'docx', sample: number) {
  const engine = kind === 'xlsx' ? xlsxEngine : docxEngine;
  const dir = `tests/fixtures/real/${kind}`;
  const names = readdirSync(dir)
    .filter((name) => isKind(name, kind))
    .toSorted();
  const models = new Map<string, unknown>();
  for (const name of names) models.set(name, await engine.parse(readFileSync(`${dir}/${name}`)));
  const faults: string[] = [];
  let pairs = 0;
  const check = (label: string, a: unknown, b: unknown) => {
    pairs++;
    if (kind === 'xlsx') {
      const [x, y] = [a, b] as Parameters<typeof xlsxEngine.diff>;
      const diff = xlsxEngine.diff(x, y);
      for (const fault of workbookCountFaults(diff)) faults.push(`${label}: ${fault}`);
      if (workbookListsNothing(diff))
        for (const field of workbookDifferences(x, y))
          faults.push(`${label}: empty, yet ${field} differ`);
    } else {
      const [x, y] = [a, b] as Parameters<typeof docxEngine.diff>;
      const diff = docxEngine.diff(x, y);
      for (const fault of documentCountFaults(diff)) faults.push(`${label}: ${fault}`);
      if (documentListsNothing(diff))
        for (const field of documentDifferences(x, y))
          faults.push(`${label}: empty, yet ${field} differ`);
    }
  };
  for (const x of names)
    for (const y of names) if (x !== y) check(`${x} → ${y}`, models.get(x), models.get(y));
  for (const name of names.slice(0, sample)) {
    const bytes = readFileSync(`${dir}/${name}`);
    const before = new Set(
      validatePackage(bytes, { cells: true }).map((p) => `${p.where}|${p.message}`),
    );
    for (const mutation of await mutations(bytes)) {
      // a file the reader refuses, or one Excel or Word would repair, is no one's version
      let parsed: unknown;
      try {
        if (
          validatePackage(mutation.bytes, { cells: true }).some(
            (p) => !before.has(`${p.where}|${p.message}`),
          )
        )
          continue;
        parsed = await engine.parse(mutation.bytes);
      } catch {
        continue;
      }
      check(`${name} → ${mutation.key}`, models.get(name), parsed);
      check(`${mutation.key} → ${name}`, parsed, models.get(name));
    }
  }
  return { pairs, faults };
}

describe('the guards over the real files and the sweep’s mutations', () => {
  it.each([
    ['xlsx', 3],
    ['docx', 3],
  ] as const)(
    '%s: counts are what is listed; an empty comparison is of equal models',
    async (kind, sample) => {
      const { pairs, faults } = await guarded(kind, sample);
      expect(pairs).toBeGreaterThan(200);
      expect(faults).toEqual([]);
    },
    240_000,
  );
});
