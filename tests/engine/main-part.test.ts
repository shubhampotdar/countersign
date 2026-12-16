/**
 * The main part is the one the root relationships name, as Excel and Word
 * find it (the server's tenth look, security must). A package naming
 * `a/xl/workbook.xml` (a second workbook) was compared by its ordinary
 * `xl/workbook.xml`, so the comparison showed one workbook while Excel opened
 * another; one naming `xl/decoy.xml` failed as an internal error. Both are a
 * plain refusal now, in both formats, as is a package naming two main parts,
 * and a part ExcelJS would take for one of the workbook's own though it is
 * elsewhere.
 */
import { describe, expect, it } from 'vitest';
import { InvalidFileError } from '../../src/engine/common/errors';
import { MAIN_PARTS, mainPartOf } from '../../src/engine/common/main-part';
import { docxEngine } from '../../src/engine/docx/engine';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { documentParts, oneSheet, ONE_CELL } from './builders/packages';
import { buildZip, type RawEntry } from './builders/zip';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';

const rootRels = (...targets: string[]): string =>
  `${XML}<Relationships xmlns="${RELS}">${targets
    .map((target, i) => `<Relationship Id="rId${i + 1}" Type="${OFFICE}" Target="${target}"/>`)
    .join('')}</Relationships>`;

/** The parts with the root relationships replaced, and `extra` parts added. */
function repointed(parts: RawEntry[], targets: string[], extra: RawEntry[] = []): Buffer {
  return buildZip([
    ...parts.map((part) =>
      part.name === '_rels/.rels' ? { ...part, content: rootRels(...targets) } : part,
    ),
    ...extra,
  ]);
}

/** The refusal reading the file gives, or undefined when it reads. */
async function refusal(
  read: (file: Buffer) => Promise<unknown>,
  file: Buffer,
): Promise<InvalidFileError | undefined> {
  try {
    await read(file);
    return undefined;
  } catch (error) {
    expect(error).toBeInstanceOf(InvalidFileError);
    return error as InvalidFileError;
  }
}

const readBook = (file: Buffer) => xlsxEngine.parse(file);
const readDoc = (file: Buffer) => docxEngine.parse(file);
const book = oneSheet(ONE_CELL);
const doc = documentParts('<w:p><w:r><w:t>Hello</w:t></w:r></w:p>');
const decoyBook = (name: string): RawEntry => ({
  name,
  content: book.find((part) => part.name === 'xl/workbook.xml')?.content ?? '',
});

describe('the main part, as the root relationships name it', () => {
  it('the standard parts read as before', async () => {
    expect(await refusal(readBook, buildZip(book))).toBeUndefined();
    expect(await refusal(readDoc, buildZip(doc))).toBeUndefined();
    expect(mainPartOf(rootRels('/xl/workbook.xml'))).toEqual({
      kind: 'xlsx',
      part: MAIN_PARTS.xlsx,
    });
    expect(mainPartOf(rootRels('word/document.xml'))).toEqual({
      kind: 'docx',
      part: MAIN_PARTS.docx,
    });
    expect(mainPartOf(undefined)).toBeNull();
  });

  it('a workbook naming a/xl/workbook.xml, a second workbook, is refused with a plain reason', async () => {
    const file = repointed(book, ['a/xl/workbook.xml'], [decoyBook('a/xl/workbook.xml')]);
    const error = await refusal(readBook, file);
    expect(error?.code).toBe('unsafe');
    expect(error?.message).toContain('“a/xl/workbook.xml”');
    expect(error?.message).not.toMatch(/could not be read/);
  });

  it('a workbook naming xl/decoy.xml is a plain refusal, not an error reading it', async () => {
    const error = await refusal(
      readBook,
      repointed(book, ['xl/decoy.xml'], [decoyBook('xl/decoy.xml')]),
    );
    expect(error?.code).toBe('unsafe');
    expect(error?.message).toContain('“xl/decoy.xml”');
  });

  it('a workbook naming two main parts is refused', async () => {
    const error = await refusal(
      readBook,
      repointed(book, ['xl/workbook.xml', 'a/xl/workbook.xml'], [decoyBook('a/xl/workbook.xml')]),
    );
    expect(error?.code).toBe('unsafe');
    expect(error?.message).toMatch(/more than one main part/);
  });

  it('a document naming a/word/document.xml, or two, is refused with a plain reason', async () => {
    const second = { name: 'a/word/document.xml', content: doc[2].content };
    const elsewhere = await refusal(readDoc, repointed(doc, ['a/word/document.xml'], [second]));
    expect(elsewhere?.code).toBe('unsafe');
    expect(elsewhere?.message).toContain('“a/word/document.xml”');
    const two = await refusal(
      readDoc,
      repointed(doc, ['word/document.xml', 'a/word/document.xml'], [second]),
    );
    expect(two?.message).toMatch(/more than one main part/);
  });

  it('a workbook named as a document, or a document as a workbook, is the wrong kind', async () => {
    expect((await refusal(readDoc, buildZip(book)))?.code).toBe('wrong-kind');
    expect((await refusal(readBook, buildZip(doc)))?.code).toBe('wrong-kind');
  });

  it('a part ExcelJS would read as a sheet, though it is elsewhere, is refused', async () => {
    const sheet = book.find((part) => part.name === 'xl/worksheets/sheet1.xml');
    const error = await refusal(
      readBook,
      buildZip([...book, { name: 'a/xl/worksheets/sheet1.xml', content: sheet?.content ?? '' }]),
    );
    expect(error?.code).toBe('unsafe');
    expect(error?.message).toContain('“a/xl/worksheets/sheet1.xml”');
  });
});
