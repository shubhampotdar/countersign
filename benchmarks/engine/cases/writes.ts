/**
 * The costliest inputs found for writing: three-way merges through each
 * writer and their self-check, inserted rows, paragraph edits and stamps.
 * Each is made of files the guard accepts at the default limits, with sheet
 * names, text and file names that are not ASCII.
 */
import { DEFAULT_LIMITS, MERGE_CELLS } from '../../../src/engine/common/limits';
import { validatePackage } from '../../../src/engine/common/validate';
import { docxEngine } from '../../../src/engine/docx/engine';
import type { DocModel } from '../../../src/engine/docx/parse';
import { applyParagraphEdits, type ParagraphEdit } from '../../../src/engine/docx/write';
import { readStamp, stampPackage } from '../../../src/engine/stamp';
import { xlsxEngine } from '../../../src/engine/xlsx/engine';
import type { WorkbookModel } from '../../../src/engine/xlsx/types';
import { applyEdits } from '../../../src/engine/xlsx/write';
import { documentParts, type Part, workbookParts, worksheet, zip } from '../files';
import { operationCase, type OperationCases } from './types';

const L = DEFAULT_LIMITS;
const LAST_ROW = 1_048_576;
const MB = 1024 * 1024;

/** A1-style column letters. */
function letters(col: number): string {
  let out = '';
  for (let c = col; c > 0; c = Math.floor((c - 1) / 26))
    out = String.fromCharCode(65 + ((c - 1) % 26)) + out;
  return out;
}

/** Sheet names that are not ASCII. */
export const sheetName = (i: number): string => `Übersicht € ${i + 1}`;

/** The workbook, its last sheet with a relationship of its own (a link): parts the patch writer does not bring. */
function withLinkedSheet(sheets: Array<Iterable<[number, number, number]>>): Buffer {
  return workbook(sheets, [
    {
      name: `xl/worksheets/_rels/sheet${sheets.length}.xml.rels`,
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`,
    },
  ]);
}

/** A workbook of these sheets (each a cell list: [row, column, value]), named by `sheetName`. */
function workbook(sheets: Array<Iterable<[number, number, number]>>, extra: Part[] = []): Buffer {
  const parts = workbookParts(
    sheets.map((cells) => {
      const rows = new Map<number, string[]>();
      for (const [r, c, value] of cells) {
        const row = rows.get(r) ?? [];
        row.push(`<c r="${letters(c)}${r}"><v>${value}</v></c>`);
        rows.set(r, row);
      }
      const xml = [...rows]
        .map(([r, cellXml]) => `<row r="${r}">${cellXml.join('')}</row>`)
        .join('');
      return worksheet(`<sheetData>${xml}</sheetData>`);
    }),
  ).map((part): Part =>
    part.name === 'xl/workbook.xml'
      ? {
          name: part.name,
          content: String(part.content).replace(
            /name="S(\d+)"/g,
            (_, n: string) => `name="${sheetName(Number(n) - 1)}"`,
          ),
        }
      : part,
  );
  return zip([...parts, ...extra]);
}

/**
 * `total` cells (the cell limit unless given) over four sheets, ten to a row;
 * `value` decides each, `shift` moves rows down.
 */
function* grid(
  sheet: number,
  value: (sheet: number, i: number) => number,
  shift = 0,
  total = L.cells,
): Generator<[number, number, number]> {
  const perSheet = Math.floor((total - 100) / 4);
  for (let i = 0; i < perSheet; i++)
    yield [1 + shift + Math.floor(i / 10), 1 + (i % 10), value(sheet, i)];
}

export const plain = (_sheet: number, i: number): number => i;
/**
 * Whether cell `i` of the grid is in an even row. Changes go to every other row:
 * a column whose every value changed has nothing left to align it with its
 * old self, so the diff takes it as deleted and inserted, and the merge is
 * rebuilt.
 */
const evenRow = (i: number): boolean => i % 20 < 10;
const gridSheets = (value = plain, total = L.cells): Array<Iterable<[number, number, number]>> =>
  [0, 1, 2, 3].map((s) => grid(s, value, 0, total));
export const fourSheets = (
  value = plain,
  shift: (sheet: number) => number = () => 0,
  total = L.cells,
): Buffer => workbook([0, 1, 2, 3].map((s) => grid(s, value, shift(s), total)));
/**
 * The merge budget (`MERGE_CELLS`) over four sheets, numbers only, so each
 * cell counts once: a larger merge is refused before any work.
 */
const mergeSheets = (value = plain, shift: (sheet: number) => number = () => 0): Buffer =>
  fourSheets(value, shift, MERGE_CELLS);
const BUDGET_TEXT = `the merge budget (${MERGE_CELLS.toLocaleString('en-US')} cells) over four sheets`;

export interface MergeInput {
  base: Buffer;
  main: Buffer;
  branch: Buffer;
}

/** The three files and their models, parsed as the server holds them before a merge. */
export interface Loaded<M> {
  files: MergeInput;
  models: [M, M, M];
}

export async function loadWorkbooks(files: MergeInput): Promise<Loaded<WorkbookModel>> {
  const models = await Promise.all(
    [files.base, files.main, files.branch].map((file) => xlsxEngine.parse(file)),
  );
  return { files, models: [models[0], models[1], models[2]] };
}

async function loadDocuments(files: MergeInput): Promise<Loaded<DocModel>> {
  const models = await Promise.all(
    [files.base, files.main, files.branch].map((file) => docxEngine.parse(file)),
  );
  return { files, models: [models[0], models[1], models[2]] };
}

/** Merge documents, write, read the written file back and check it against both sides, as the server does. */
async function mergeDocuments(input: Loaded<DocModel>): Promise<unknown> {
  const result = docxEngine.merge(...input.models, {});
  const written = await result.write(input.files);
  const check = result.selfCheck(await docxEngine.parse(written.buffer));
  if (!check.ok) throw new Error(`self-check failed: ${check.residue.slice(0, 3).join('; ')}`);
  return check;
}

/** Merge, write, read the written file back and check it against both sides, as the server does. */
export async function mergeWorkbooks(
  input: Loaded<WorkbookModel>,
  writer: 'patch' | 'rebuild',
): Promise<unknown> {
  const result = xlsxEngine.merge(...input.models, {});
  const written = await result.write(input.files);
  if (written.writer !== writer)
    throw new Error(`expected the ${writer} writer, got ${written.writer}`);
  const check = result.selfCheck(await xlsxEngine.parse(written.buffer));
  if (!check.ok) throw new Error(`self-check failed: ${check.residue.slice(0, 3).join('; ')}`);
  return check;
}

/** A merge written and read back, ready for its self-check, which alone is measured. */
interface Written {
  check: (written: WorkbookModel) => { ok: boolean; residue: string[] };
  written: WorkbookModel;
}

async function writtenMerge(input: Loaded<WorkbookModel>): Promise<Written> {
  const result = xlsxEngine.merge(...input.models, {});
  const written = await result.write(input.files);
  return { check: result.selfCheck, written: await xlsxEngine.parse(written.buffer) };
}

/** The self-check alone, on a merge already written and read back. */
function selfCheck(input: Written): unknown {
  const check = input.check(input.written);
  if (!check.ok) throw new Error(`self-check failed: ${check.residue.slice(0, 3).join('; ')}`);
  return check;
}

/** A document of the paragraph limit, each paragraph's text from `text`. */
export const document = (text: (i: number) => string, count = L.paragraphs - 10): Buffer =>
  zip(
    documentParts(
      Array.from(
        { length: count },
        (_, i) => `<w:p><w:r><w:t xml:space="preserve">${text(i)}</w:t></w:r></w:p>`,
      ).join(''),
    ),
  );

/**
 * Runs in each paragraph of `runsDocument`, and as many paragraphs as the
 * node limit allows: a paragraph is 2 nodes (its element, and the space
 * attribute of its first text) and 3 a run (the run, its text element, the text).
 */
const NODE_RUNS = 4;
const NODE_PARAGRAPHS = Math.floor((L.documentNodes - 1000) / (2 + 3 * NODE_RUNS));

/**
 * A document at the node limit, the most XML elements a version can bring:
 * paragraphs whose first run is `text`, then runs of filler near the text limit.
 */
const runsDocument = (text: (i: number) => string): Buffer => {
  const length = Math.floor(L.text / 2 / NODE_PARAGRAPHS / NODE_RUNS) - 20;
  const filler = `<w:r><w:t>${'t'.repeat(length)}</w:t></w:r>`.repeat(NODE_RUNS - 1);
  return zip(
    documentParts(
      Array.from(
        { length: NODE_PARAGRAPHS },
        (_, i) => `<w:p><w:r><w:t xml:space="preserve">${text(i)}</w:t></w:r>${filler}</w:p>`,
      ).join(''),
    ),
  );
};

export const paragraph = (i: number): string => `Absatz ${i}: Die Größe der Wohnung beträgt 80 m².`;

const STAMP = {
  versionId: 12,
  fileId: 3,
  fileName: 'Prüfbericht Größe.xlsx',
  label: 'Main version 12',
  sha256: 'ab'.repeat(32),
  downloadedAt: '2026-12-10T09:00:00Z',
};

/** As many parts as allowed, filling the size limit, with names that are not ASCII. */
function manyParts(): Buffer {
  const count = L.zipEntries - 10;
  const size = Math.floor((L.uncompressedBytes - MB) / count);
  return workbook(
    [[[1, 1, 1]]],
    Array.from({ length: count }, (_, i) => ({
      name: `xl/media/Größe${i}.bin`,
      content: Buffer.alloc(size, i & 0xff),
    })),
  );
}

export const CASES: OperationCases = {
  'merge-patch': operationCase({
    operation: 'three-way merge: patch writer, read back, self-check',
    what: `${BUDGET_TEXT}; Main changes every other row of one sheet, the draft every other row of another`,
    prepare: async (): Promise<MergeInput> => ({
      base: mergeSheets(),
      main: mergeSheets((s, i) => (s === 0 && evenRow(i) ? -i - 1 : i)),
      branch: mergeSheets((s, i) => (s === 1 && evenRow(i) ? i + 0.5 : i)),
    }),
    load: loadWorkbooks,
    run: (input: Loaded<WorkbookModel>) => mergeWorkbooks(input, 'patch'),
  }),
  'merge-rebuild': operationCase({
    operation: 'three-way merge: rebuild writer, read back, self-check',
    what: `${BUDGET_TEXT}; Main changes every other row of one sheet, the draft adds a sheet with a link of its own (which the patch writer does not bring, so the whole workbook is written again)`,
    prepare: async (): Promise<MergeInput> => {
      // a cell short of the budget, for the draft's new sheet
      const total = MERGE_CELLS - 1;
      return {
        base: workbook(gridSheets(plain, total)),
        main: workbook(gridSheets((s, i) => (s === 0 && evenRow(i) ? -i - 1 : i), total)),
        branch: withLinkedSheet([...gridSheets(plain, total), [[1, 1, 42]]]),
      };
    },
    load: loadWorkbooks,
    run: (input: Loaded<WorkbookModel>) => mergeWorkbooks(input, 'rebuild'),
  }),
  'merge-sheet-added': operationCase({
    operation: 'three-way merge: a sheet added, patch writer, read back, self-check',
    what: `${BUDGET_TEXT}; Main changes every other row of one sheet, the draft adds the fourth sheet (a quarter of the budget), which the patch writer brings into Main's file`,
    prepare: async (): Promise<MergeInput> => {
      const total = MERGE_CELLS;
      const three = (value: typeof plain) => [0, 1, 2].map((s) => grid(s, value, 0, total));
      return {
        base: workbook(three(plain)),
        main: workbook(three((s, i) => (s === 0 && evenRow(i) ? -i - 1 : i))),
        branch: workbook([...three(plain), grid(3, plain, 0, total)]),
      };
    },
    load: loadWorkbooks,
    run: (input: Loaded<WorkbookModel>) => mergeWorkbooks(input, 'patch'),
  }),
  'merge-rows-inserted': operationCase({
    operation: 'three-way merge: rows inserted on every sheet, read back, self-check',
    what: `${BUDGET_TEXT}; Main inserts a row above every sheet's cells (each row regenerated), the draft changes every other row of one sheet`,
    prepare: async (): Promise<MergeInput> => ({
      base: mergeSheets(),
      main: mergeSheets(plain, () => 1),
      branch: mergeSheets((s, i) => (s === 2 && evenRow(i) ? i + 0.5 : i)),
    }),
    load: loadWorkbooks,
    run: (input: Loaded<WorkbookModel>) => mergeWorkbooks(input, 'patch'),
  }),
  'selfcheck-rows-inserted': operationCase({
    operation: 'self-check of a merged workbook read back',
    what: `the merge of merge-rows-inserted, written and read back beforehand: the check alone, which once aligned every sheet of each side with the file again`,
    prepare: async (): Promise<MergeInput> => ({
      base: mergeSheets(),
      main: mergeSheets(plain, () => 1),
      branch: mergeSheets((s, i) => (s === 2 && evenRow(i) ? i + 0.5 : i)),
    }),
    load: async (files: MergeInput) => writtenMerge(await loadWorkbooks(files)),
    run: selfCheck,
  }),
  'merge-far-rows': operationCase({
    operation:
      'three-way merge: sheets reaching the row limit, a row inserted, read back, self-check',
    what: `a sheet reaching row ${LAST_ROW.toLocaleString('en-US')} and one reaching the rest of the row limit, a cell every 100 rows; Main inserts a row at the top of the tall sheet, the draft changes the last cell of the other`,
    prepare: async (): Promise<MergeInput> => {
      // the tall sheet reaches one row short of the last, and the last once a row is inserted
      const tall = (shift: number): Array<[number, number, number]> => [
        ...Array.from({ length: LAST_ROW / 100 - 1 }, (_, i): [number, number, number] => [
          i * 100 + 1 + shift,
          1,
          i,
        ]),
        [LAST_ROW - 1 + shift, 2, 1],
      ];
      const count = Math.floor((L.rows - LAST_ROW) / 100);
      const short = (last: number): Array<[number, number, number]> =>
        Array.from({ length: count }, (_, i): [number, number, number] => [
          (i + 1) * 100,
          1,
          i === count - 1 ? last : i,
        ]);
      return {
        base: workbook([tall(0), short(0)]),
        main: workbook([tall(1), short(0)]),
        branch: workbook([tall(0), short(7)]),
      };
    },
    load: loadWorkbooks,
    run: (input: Loaded<WorkbookModel>) => mergeWorkbooks(input, 'patch'),
  }),
  'applyEdits-insert-row': operationCase({
    operation: 'applyEdits: a row inserted',
    what: 'the cell limit over four sheets, a row inserted at the top of the first (every row after it rewritten)',
    prepare: async () => fourSheets(),
    run: (file) => applyEdits(file, [{ kind: 'insertRow', sheet: sheetName(0), row: 1 }]),
  }),
  'merge-documents': operationCase({
    operation: 'three-way merge of documents: write, read back, self-check',
    what: `${(L.paragraphs - 10).toLocaleString('en-US')} paragraphs; Main rewords every fourth, the draft every fourth after the second`,
    prepare: async (): Promise<MergeInput> => ({
      base: document(paragraph),
      main: document((i) => (i % 4 === 0 ? `${paragraph(i)} Geändert.` : paragraph(i))),
      branch: document((i) => (i % 4 === 2 ? `Neu: ${paragraph(i)}` : paragraph(i))),
    }),
    load: loadDocuments,
    run: mergeDocuments,
  }),
  'merge-documents-nodes': operationCase({
    operation: 'three-way merge of documents: write, read back, self-check',
    what: `${NODE_PARAGRAPHS.toLocaleString('en-US')} paragraphs of ${NODE_RUNS} runs, at the document node limit and near the text limit; Main rewords every fourth, the draft every fourth after the second`,
    prepare: async (): Promise<MergeInput> => ({
      base: runsDocument(paragraph),
      main: runsDocument((i) => (i % 4 === 0 ? `${paragraph(i)} Geändert.` : paragraph(i))),
      branch: runsDocument((i) => (i % 4 === 2 ? `Neu: ${paragraph(i)}` : paragraph(i))),
    }),
    load: loadDocuments,
    run: mergeDocuments,
  }),
  applyParagraphEdits: operationCase({
    operation: 'applyParagraphEdits',
    what: `${(L.paragraphs - 10).toLocaleString('en-US')} paragraphs, every tenth reworded, an insertion after every hundredth`,
    prepare: async () => document(paragraph),
    run: (file) =>
      applyParagraphEdits(file, [
        ...Array.from({ length: (L.paragraphs - 10) / 10 }, (_, k) => ({
          index: k * 10,
          text: `Geänderte Größe ${k}`,
        })),
        ...Array.from({ length: (L.paragraphs - 10) / 100 }, (_, k) => ({
          index: k * 100 + 5,
          text: `Eingefügt ${k}`,
          op: 'insertAfter' as const,
        })),
      ]),
  }),
  'applyParagraphEdits-every-fifth': operationCase({
    operation: 'applyParagraphEdits',
    what: `${L.paragraphs.toLocaleString('en-US')} paragraphs (the limit), an edit at every fifth: in turn reworded, a paragraph inserted after it, deleted`,
    prepare: async () => document((i) => `p ${i}`, L.paragraphs),
    run: (file) => {
      const edits: ParagraphEdit[] = [];
      for (let index = 0; index < L.paragraphs; index += 5) {
        if (index % 3 === 0) edits.push({ index, text: `changed ${index}` });
        else if (index % 3 === 1) edits.push({ index, text: `after ${index}`, op: 'insertAfter' });
        else edits.push({ index, text: '', op: 'delete' });
      }
      return applyParagraphEdits(file, edits);
    },
  }),
  'validate-shared-column': operationCase({
    operation: 'validatePackage (cells), the written file’s check',
    what: 'one shared formula group of 150,000 cells over a whole column',
    prepare: async () => {
      const rows = 150_000;
      const cell = (r: number): string =>
        r === 1
          ? `<c r="C1"><f t="shared" ref="C1:C${rows}" si="0">B1*2</f><v>2</v></c>`
          : `<c r="C${r}"><f t="shared" si="0"/><v>${r * 2}</v></c>`;
      const data = Array.from(
        { length: rows },
        (_, i) => `<row r="${i + 1}"><c r="B${i + 1}"><v>${i + 1}</v></c>${cell(i + 1)}</row>`,
      ).join('');
      return zip(workbookParts([worksheet(`<sheetData>${data}</sheetData>`)]));
    },
    run: (file) => validatePackage(file, { cells: true }),
  }),
  stampPackage: operationCase({
    operation: 'stampPackage',
    what: `${(L.zipEntries - 10).toLocaleString('en-US')} parts with names that are not ASCII, filling the size limit`,
    prepare: async () => manyParts(),
    run: (file) => stampPackage(file, STAMP),
  }),
  readStamp: operationCase({
    operation: 'readStamp',
    what: 'the stampPackage case, stamped',
    prepare: async () => stampPackage(manyParts(), STAMP),
    run: async (file) => {
      const reading = await readStamp(file);
      if (reading?.stamp.fileName !== STAMP.fileName) throw new Error('the stamp was not read');
      return reading;
    },
  }),
};
