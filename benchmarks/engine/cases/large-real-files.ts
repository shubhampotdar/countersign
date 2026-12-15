/**
 * The two largest real files in the fixtures, from Apache POI's test files:
 * 58325_db.xlsx (2.7 MB) and saut_page.docx (3.0 MB). Built inputs find the
 * worst cases the limits allow; these keep the bar honest about what real
 * files hold that built ones do not (styles, drawings, many parts). Each is
 * read with the engine's own reader; Main and the draft are the file with
 * one edit each, made with the engine's writers, both in preparation.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { docxEngine } from '../../../src/engine/docx/engine';
import { diffDocs } from '../../../src/engine/docx/diff';
import { parseDocx } from '../../../src/engine/docx/parse';
import { redlineDocx } from '../../../src/engine/docx/redline';
import { applyParagraphEdits } from '../../../src/engine/docx/write';
import { diffWorkbooks } from '../../../src/engine/xlsx/diff';
import { xlsxEngine } from '../../../src/engine/xlsx/engine';
import { parseXlsx } from '../../../src/engine/xlsx/parse';
import { applyEdits } from '../../../src/engine/xlsx/write';
import { operationCase, type OperationCases } from './types';

const REAL = join(import.meta.dirname, '../../../tests/fixtures/real');
const WORKBOOK = join(REAL, 'xlsx/58325_db.xlsx');
const DOCUMENT = join(REAL, 'docx/saut_page.docx');

interface Three {
  base: Buffer;
  main: Buffer;
  branch: Buffer;
}

/** The workbook, Main with a number typed in its first sheet's A1, the draft with one typed in its last sheet's B2. */
async function workbooks(): Promise<Three> {
  const base = readFileSync(WORKBOOK);
  const sheets = (await parseXlsx(base)).sheets;
  const first = sheets[0]?.name ?? 'Sheet1';
  const last = sheets[sheets.length - 1]?.name ?? first;
  return {
    base,
    main: await applyEdits(base, [{ kind: 'set', sheet: first, addr: 'A1', input: '42' }]),
    branch: await applyEdits(base, [{ kind: 'set', sheet: last, addr: 'B2', input: '7' }]),
  };
}

/** The document, Main with its first paragraph reworded, the draft with a paragraph inserted after its last. */
async function documents(): Promise<Three> {
  const base = readFileSync(DOCUMENT);
  const paragraphs = (await parseDocx(base)).blocks.filter((block) => block.kind === 'p');
  const first = paragraphs[0]?.index ?? 0;
  const last = paragraphs[paragraphs.length - 1]?.index ?? 0;
  return {
    base,
    main: await applyParagraphEdits(base, [{ index: first, text: 'Reworded by Main.' }]),
    branch: await applyParagraphEdits(base, [
      { index: last, text: 'Added by the draft.', op: 'insertAfter' },
    ]),
  };
}

const parsedThree = async <M>(files: Three, parse: (file: Buffer) => Promise<M>) => ({
  files,
  models: await Promise.all([parse(files.base), parse(files.main), parse(files.branch)]),
});

export const CASES: OperationCases = {
  'real-58325-read': operationCase({
    operation: 'parseXlsx',
    what: '58325_db.xlsx (Apache POI, 2.7 MB), read',
    prepare: async () => readFileSync(WORKBOOK),
    run: (file: Buffer) => parseXlsx(file),
  }),
  'real-58325-compare': operationCase({
    operation: 'diffWorkbooks',
    what: '58325_db.xlsx against itself with a number typed in A1 of its first sheet',
    prepare: workbooks,
    load: async (files: Three) => Promise.all([parseXlsx(files.base), parseXlsx(files.main)]),
    run: ([a, b]) => diffWorkbooks(a, b),
  }),
  'real-58325-edit': operationCase({
    operation: 'applyEdits',
    what: '58325_db.xlsx, a number typed in C3 of its first sheet',
    prepare: workbooks,
    run: async (files: Three) => {
      const sheet = (await parseXlsx(files.base)).sheets[0]?.name ?? 'Sheet1';
      return applyEdits(files.base, [{ kind: 'set', sheet, addr: 'C3', input: '1' }]);
    },
  }),
  'real-58325-merge': operationCase({
    operation: 'three-way merge: write, read back, self-check',
    what: '58325_db.xlsx; Main types in its first sheet, the draft in its last',
    prepare: workbooks,
    load: (files: Three) => parsedThree(files, (file) => xlsxEngine.parse(file)),
    run: async ({ files, models }) => {
      const result = xlsxEngine.merge(models[0], models[1], models[2], {});
      const written = await result.write(files);
      const check = result.selfCheck(await xlsxEngine.parse(written.buffer));
      if (!check.ok) throw new Error(`self-check failed: ${check.residue.slice(0, 3).join('; ')}`);
      return check;
    },
  }),
  'real-saut-read': operationCase({
    operation: 'parseDocx',
    what: 'saut_page.docx (Apache POI, 3.0 MB), read',
    prepare: async () => readFileSync(DOCUMENT),
    run: (file: Buffer) => parseDocx(file),
  }),
  'real-saut-compare': operationCase({
    operation: 'diffDocs',
    what: 'saut_page.docx against itself with its first paragraph reworded',
    prepare: documents,
    load: async (files: Three) => Promise.all([parseDocx(files.base), parseDocx(files.main)]),
    run: ([a, b]) => diffDocs(a, b),
  }),
  'real-saut-edit': operationCase({
    operation: 'applyParagraphEdits',
    what: 'saut_page.docx, a paragraph inserted after its last',
    prepare: documents,
    run: async (files: Three) => {
      const paragraphs = (await parseDocx(files.base)).blocks.filter((b) => b.kind === 'p');
      const index = paragraphs[paragraphs.length - 1]?.index ?? 0;
      return applyParagraphEdits(files.base, [{ index, text: 'Added.', op: 'insertAfter' }]);
    },
  }),
  'real-saut-merge': operationCase({
    operation: 'three-way merge of documents: write, read back, self-check',
    what: 'saut_page.docx; Main rewords its first paragraph, the draft adds one after its last',
    prepare: documents,
    load: (files: Three) => parsedThree(files, (file) => docxEngine.parse(file)),
    run: async ({ files, models }) => {
      const result = docxEngine.merge(models[0], models[1], models[2], {});
      const written = await result.write(files);
      const check = result.selfCheck(await docxEngine.parse(written.buffer));
      if (!check.ok) throw new Error(`self-check failed: ${check.residue.slice(0, 3).join('; ')}`);
      return check;
    },
  }),
  'real-saut-redline': operationCase({
    operation: 'redlineDocx',
    what: 'saut_page.docx against itself with its first paragraph reworded, as tracked changes',
    prepare: documents,
    run: ({ base, main }: Three) =>
      redlineDocx(base, main, 'Benchmark', new Date('2026-12-10T00:00:00Z')),
  }),
};
