/**
 * Every writer copies a part it did not change as the compressed bytes the
 * upload held, verified when the file was read: a workbook's pictures are
 * neither inflated nor compressed again, so writing a file with 128 MB of them
 * costs a copy, not seconds of compression and the memory it takes. A part
 * the writer changed or added is compressed afresh, and the file it writes is
 * one the engine accepts.
 */
import { describe, expect, it } from 'vitest';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { readPackage } from '../../src/engine/common/archive';
import { findDirectory, readEntries, type ZipEntry } from '../../src/engine/common/zip';
import { docxEngine } from '../../src/engine/docx/engine';
import { redlineDocx } from '../../src/engine/docx/redline';
import { applyParagraphEdits } from '../../src/engine/docx/write';
import { stampPackage } from '../../src/engine/stamp';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { applyEdits, recalcXlsx } from '../../src/engine/xlsx/write';
import { documentParts, workbookParts, worksheet } from './builders/packages';
import { buildZip, type RawEntry } from './builders/zip';

/** Bytes that do not compress, as a picture's do. */
function noise(length: number, seed: number): Buffer {
  const bytes = Buffer.alloc(length);
  let state = seed;
  for (let i = 0; i < length; i++) {
    state = (state * 1_103_515_245 + 12_345) % 2_147_483_648;
    bytes[i] = state >>> 16;
  }
  return bytes;
}

/** Two pictures, one stored and one deflated, under `folder`. */
const pictures = (folder: string): RawEntry[] => [
  { name: `${folder}/media/image1.png`, content: noise(40_000, 1), stored: true },
  { name: `${folder}/media/Größe.png`, content: noise(40_000, 2), flags: 0x0800 },
];

/** Each entry of a zip with the compressed bytes it holds. */
function compressed(file: Buffer): Map<string, { entry: ZipEntry; bytes: Buffer }> {
  return new Map(
    readEntries(file, findDirectory(file)).map((entry) => [
      entry.name,
      { entry, bytes: file.subarray(entry.dataStart, entry.dataEnd) },
    ]),
  );
}

/** `written` holds each picture of `upload` as the very bytes the upload held, and is accepted. */
function expectCopied(upload: Buffer, written: Buffer, folder: string, changed: string): void {
  const before = compressed(upload);
  const after = compressed(written);
  for (const { name } of pictures(folder)) {
    const was = before.get(name);
    const is = after.get(name);
    expect(is?.entry.method, name).toBe(was?.entry.method);
    expect(is?.entry.crc32, name).toBe(was?.entry.crc32);
    expect(is?.bytes.equals(was?.bytes ?? Buffer.alloc(0)), `${name} copied byte for byte`).toBe(
      true,
    );
  }
  // what the writer changed is compressed afresh
  expect(after.get(changed)?.entry.method).toBe(8);
  expect(after.get(changed)?.bytes.equals(before.get(changed)?.bytes ?? Buffer.alloc(0))).toBe(
    false,
  );
  expect(() => readPackage(written, DEFAULT_LIMITS)).not.toThrow();
}

const SHEET = worksheet(
  '<sheetData><row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1*10</f><v>0</v></c></row></sheetData>',
);
const book = (sheet = SHEET): Buffer => buildZip([...workbookParts([sheet]), ...pictures('xl')]);

const BODY =
  '<w:p><w:r><w:t>Rent is due monthly.</w:t></w:r></w:p><w:p><w:r><w:t>The term is one year.</w:t></w:r></w:p>';
const document = (body = BODY): Buffer => buildZip([...documentParts(body), ...pictures('word')]);

const STAMP = {
  versionId: 3,
  fileId: 4,
  fileName: 'Größe.xlsx',
  label: 'Main version 3',
  sha256: 'cd',
  downloadedAt: '2026-12-10',
};

describe('writing a workbook', () => {
  const SHEET_PART = 'xl/worksheets/sheet1.xml';

  it('copies the pictures when a cell is typed, a row inserted or the formulas recalculated', async () => {
    const upload = book();
    expectCopied(
      upload,
      await applyEdits(upload, [{ kind: 'set', sheet: 'S1', addr: 'A1', input: '3' }]),
      'xl',
      SHEET_PART,
    );
    expectCopied(
      upload,
      await applyEdits(upload, [{ kind: 'insertRow', sheet: 'S1', row: 1 }]),
      'xl',
      SHEET_PART,
    );
    expectCopied(upload, await recalcXlsx(upload), 'xl', SHEET_PART);
  });

  it('copies the pictures when a merge is written, and when a copy is stamped', async () => {
    const base = book();
    const main = book(SHEET.replace('<v>2</v>', '<v>5</v>'));
    const draft = book(SHEET.replace('<f>A1*10</f>', '<f>A1*20</f>'));
    const [baseModel, mainModel, draftModel] = await Promise.all(
      [base, main, draft].map((file) => xlsxEngine.parse(file)),
    );
    const merged = await xlsxEngine
      .merge(baseModel, mainModel, draftModel, {})
      .write({ base, main, branch: draft });
    expect(merged.writer).toBe('patch');
    expectCopied(main, merged.buffer, 'xl', SHEET_PART);
    expectCopied(main, await stampPackage(main, STAMP), 'xl', 'docProps/custom.xml');
  });
});

describe('writing a document', () => {
  const DOCUMENT_PART = 'word/document.xml';

  it('copies the pictures when paragraphs are edited, a redline is made or a copy is stamped', async () => {
    const upload = document();
    expectCopied(
      upload,
      await applyParagraphEdits(upload, [{ index: 0, text: 'Rent is due weekly.' }]),
      'word',
      DOCUMENT_PART,
    );
    const later = document(BODY.replace('monthly', 'weekly'));
    expectCopied(
      later,
      await redlineDocx(upload, later, 'Größe', new Date('2026-12-10')),
      'word',
      DOCUMENT_PART,
    );
    expectCopied(upload, await stampPackage(upload, STAMP), 'word', 'docProps/custom.xml');
  });

  it('copies the pictures when a merge is written', async () => {
    const base = document();
    const main = document(BODY.replace('monthly', 'weekly'));
    const draft = document(BODY.replace('one year', 'two years'));
    const [baseModel, mainModel, draftModel] = await Promise.all(
      [base, main, draft].map((file) => docxEngine.parse(file)),
    );
    const merged = await docxEngine
      .merge(baseModel, mainModel, draftModel, {})
      .write({ base, main, branch: draft });
    expectCopied(main, merged.buffer, 'word', DOCUMENT_PART);
  });
});
