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
import JSZip from 'jszip';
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

/** The parts with every name `rename` gives a new spelling for renamed (the root relationships and content types kept). */
const renamed = (parts: RawEntry[], rename: Record<string, string>): RawEntry[] =>
  parts.map((part) => (rename[part.name] ? { ...part, name: rename[part.name] } : part));

/** Every entry name of a written package. */
const entryNames = async (file: Buffer): Promise<string[]> =>
  Object.keys((await JSZip.loadAsync(file)).files).toSorted();

// part names compare without case, and a percent-escape of a plain character is that character
// (OPC, Part 2 §6.2.2): the main part spelled so is the standard part (the fifteenth review, should 5)
describe('the main part spelled another way', () => {
  it('a target in other case, or percent-escaped, names the standard part', async () => {
    for (const target of ['xl/Workbook.xml', 'XL/WORKBOOK.XML', 'xl/work%62ook.xml'])
      expect(mainPartOf(rootRels(target)), target).toEqual({ kind: 'xlsx', part: MAIN_PARTS.xlsx });
    expect(mainPartOf(rootRels('word/Document.xml'))).toEqual({
      kind: 'docx',
      part: MAIN_PARTS.docx,
    });
    expect(await refusal(readBook, repointed(book, ['xl/Workbook.xml']))).toBeUndefined();
    expect(await refusal(readDoc, repointed(doc, ['WORD/document.xml']))).toBeUndefined();
  });

  it('a workbook naming its main part in other case compares as the same file', async () => {
    const original = await xlsxEngine.parse(buildZip(book));
    for (const target of ['xl/Workbook.xml', 'XL/WORKBOOK.XML']) {
      const spelled = await xlsxEngine.parse(repointed(book, [target]));
      expect(xlsxEngine.diff(original, spelled).summary, target).toBe('No changes');
    }
  });

  it('a backslash is no path separator: still refused', () => {
    expect(() => mainPartOf(rootRels('xl\\workbook.xml'))).toThrow(
      /not where Excel or Word keep it/,
    );
  });

  it('a workbook whose entries are in other case is read, merged and written under its own names', async () => {
    const file = repointed(
      renamed(book, {
        'xl/workbook.xml': 'xl/Workbook.xml',
        'xl/_rels/workbook.xml.rels': 'xl/_rels/Workbook.xml.rels',
      }),
      ['xl/Workbook.xml'],
    );
    const model = await xlsxEngine.parse(file);
    expect(model.sheets.length).toBe(1);
    const merged = xlsxEngine.merge(model, model, model, {});
    const out = await merged.write({ base: file, main: file, branch: file });
    expect(merged.selfCheck(await xlsxEngine.parse(out.buffer)).ok).toBe(true);
    const names = await entryNames(out.buffer);
    expect(names).toContain('xl/Workbook.xml');
    expect(names.filter((name) => name.toLowerCase() === 'xl/workbook.xml')).toHaveLength(1);
  });

  it('a document whose main part is in other case is read and merged', async () => {
    const file = repointed(renamed(doc, { 'word/document.xml': 'word/Document.xml' }), [
      'word/Document.xml',
    ]);
    const model = await docxEngine.parse(file);
    expect(model.blocks.map((block) => block.text)).toEqual(['Hello']);
    const merged = docxEngine.merge(model, model, model, {});
    const out = await merged.write({ base: file, main: file, branch: file });
    const names = await entryNames(out.buffer);
    expect(names.filter((name) => name.toLowerCase() === 'word/document.xml')).toEqual([
      'word/Document.xml',
    ]);
  });

  it('a main part under another name altogether stays refused, in plain words', async () => {
    const second = { name: 'word/document2.xml', content: doc[2].content };
    const error = await refusal(
      readDoc,
      repointed(
        doc.filter((part) => part.name !== 'word/document.xml'),
        ['word/document2.xml'],
        [second],
      ),
    );
    expect(error?.code).toBe('unsafe');
    expect(error?.message).toContain('“word/document2.xml”');
  });
});

// the server's eleventh look, security: relationships are read by namespace, not by prefix, and
// only the office document type itself names the main part, in either form
const LOOK_ALIKE = 'http://example.com/officeDocument';
const STRICT_OFFICE = 'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument';
const rel = (prefix: string, type: string, target: string, id = 'rIdX') =>
  `<${prefix}Relationship${prefix ? ` xmlns:${prefix.slice(0, -1)}="${RELS}"` : ''} Id="${id}" Type="${type}" Target="${target}"/>`;
const relsOf = (...relationships: string[]) =>
  `${XML}<Relationships xmlns="${RELS}">${relationships.join('')}</Relationships>`;

/** The parts with the root relationships written as given, and `extra` parts added. */
const withRoot = (parts: RawEntry[], text: string, extra: RawEntry[] = []): Buffer =>
  buildZip([
    ...parts.map((part) => (part.name === '_rels/.rels' ? { ...part, content: text } : part)),
    ...extra,
  ]);

describe.each([
  {
    kind: 'workbook',
    parts: book,
    read: readBook,
    main: 'xl/workbook.xml',
    decoy: decoyBook('xl/decoy.xml'),
    diff: async (a: Buffer, b: Buffer) =>
      xlsxEngine.diff(await xlsxEngine.parse(a), await xlsxEngine.parse(b)).summary,
  },
  {
    kind: 'document',
    parts: doc,
    read: readDoc,
    main: 'word/document.xml',
    decoy: { name: 'word/decoy.xml', content: doc[2].content },
    diff: async (a: Buffer, b: Buffer) =>
      docxEngine.diff(await docxEngine.parse(a), await docxEngine.parse(b)).summary,
  },
])('the main part of a $kind, read as Office reads it', ({ parts, read, main, decoy, diff }) => {
  it('a look-alike type naming the main part, the real one prefixed naming a decoy: refused', async () => {
    const file = withRoot(
      parts,
      relsOf(rel('', LOOK_ALIKE, main, 'rId1'), rel('p:', OFFICE, decoy.name)),
      [decoy],
    );
    const error = await refusal(read, file);
    expect(error?.code).toBe('unsafe');
    expect(error?.message).toContain(`“${decoy.name}”`);
  });

  it('a look-alike type naming a decoy, the real one prefixed naming the main part: that part is read', async () => {
    const file = withRoot(
      parts,
      relsOf(rel('', LOOK_ALIKE, decoy.name, 'rId1'), rel('p:', OFFICE, main)),
      [decoy],
    );
    expect(await refusal(read, file)).toBeUndefined();
    // what is compared is the main part's: nothing differs but the decoy part the file also holds
    expect(await diff(withRoot(parts, relsOf(rel('', OFFICE, main, 'rId1')), [decoy]), file)).toBe(
      'No changes',
    );
  });

  it('only a look-alike type: refused, as Office finds no main part', async () => {
    const error = await refusal(read, withRoot(parts, relsOf(rel('', LOOK_ALIKE, main, 'rId1'))));
    expect(error?.code).toBe('unsafe');
    expect(error?.message).toMatch(/type Excel and Word do not know/);
  });

  it('the whole list under a prefix is read', async () => {
    const text = `${XML}<r:Relationships xmlns:r="${RELS}"><r:Relationship Id="rId1" Type="${OFFICE}" Target="${main}"/></r:Relationships>`;
    expect(await refusal(read, withRoot(parts, text))).toBeUndefined();
  });

  it('an entry in another namespace, which cannot be read, is refused', async () => {
    const text = relsOf(
      rel('', OFFICE, main, 'rId1'),
      `<x:Relationship xmlns:x="urn:other" Id="rIdX" Type="${OFFICE}" Target="${decoy.name}"/>`,
    );
    const error = await refusal(read, withRoot(parts, text, [decoy]));
    expect(error?.code).toBe('unsafe');
    expect(error?.message).toMatch(/cannot be read/);
  });

  it('an office document relationship in each form is two main parts: refused', async () => {
    const text = relsOf(rel('', OFFICE, main, 'rId1'), rel('', STRICT_OFFICE, decoy.name));
    const error = await refusal(read, withRoot(parts, text, [decoy]));
    expect(error?.message).toMatch(/more than one main part/);
  });

  // the server's twelfth look: Type is an xsd:anyURI, whose whitespace collapses, so Office may read
  // a type written with spaces around it as the office document's; written so, it is refused, alone
  // or beside the real one, whichever way Office reads it
  it.each([
    ['a space before', ` ${OFFICE}`],
    ['a space after', `${OFFICE} `],
    ['a tab', `${OFFICE}\t`],
    ['an escaped tab', `&#9;${OFFICE}`],
    ['a newline', `\n${OFFICE}`],
    ['an escaped newline', `${OFFICE}&#10;`],
    ['the Strict type, spaces after', `${STRICT_OFFICE}  `],
  ])('a second office document relationship with %s: refused', async (_, type) => {
    const text = relsOf(rel('', OFFICE, main, 'rId1'), rel('', type, decoy.name));
    const error = await refusal(read, withRoot(parts, text, [decoy]));
    expect(error?.code).toBe('unsafe');
    expect(error?.message).toMatch(/written with spaces/);
  });

  it('the only office document relationship, its type written with spaces: refused', async () => {
    const error = await refusal(
      read,
      withRoot(parts, relsOf(rel('', ` ${OFFICE}\n`, main, 'rId1'))),
    );
    expect(error?.code).toBe('unsafe');
    expect(error?.message).toMatch(/written with spaces/);
  });

  // the twelfth look, minor: only Internal, or no TargetMode, is inside the package
  it.each(['external', 'EXTERNAL', ' External', 'Outside'])(
    'a main part whose TargetMode is %j: refused as outside the file',
    async (mode) => {
      const text = relsOf(
        `<Relationship Id="rId1" Type="${OFFICE}" Target="${main}" TargetMode="${mode}"/>`,
      );
      const error = await refusal(read, withRoot(parts, text));
      expect(error?.code).toBe('unsafe');
      expect(error?.message).toMatch(/outside itself/);
    },
  );

  it('a main part whose TargetMode is Internal is read', async () => {
    const text = relsOf(
      `<Relationship Id="rId1" Type="${OFFICE}" Target="${main}" TargetMode="Internal"/>`,
    );
    expect(await refusal(read, withRoot(parts, text))).toBeUndefined();
  });

  it('a relationship inside a comment is no relationship', async () => {
    const text = relsOf(`<!--${rel('', OFFICE, decoy.name)}-->`, rel('', OFFICE, main, 'rId1'));
    const file = withRoot(parts, text, [decoy]);
    expect(await refusal(read, file)).toBeUndefined();
  });
});
