/**
 * Minimal workbooks and documents written part by part, for the files no
 * Office writer would make: the tests decide every byte of the XML.
 */
import type { RawEntry } from './zip';

const XML = '<?xml version="1.0" encoding="UTF-8"?>';
const PACKAGE_RELATIONSHIPS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SPREADSHEET = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** A sheet's content of one cell, A1 = 1. */
export const ONE_CELL = '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>';

/** A worksheet part around `inner`. */
export const worksheet = (inner: string): string =>
  `${XML}<worksheet xmlns="${SPREADSHEET}">${inner}</worksheet>`;

const contentTypes = (overrides: [string, string][]): RawEntry => ({
  name: '[Content_Types].xml',
  content: `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides
    .map(([part, type]) => `<Override PartName="/${part}" ContentType="${type}"/>`)
    .join('')}</Types>`,
});

const packageRels = (target: string): RawEntry => ({
  name: '_rels/.rels',
  content: `${XML}<Relationships xmlns="${PACKAGE_RELATIONSHIPS}"><Relationship Id="rId1" Type="${OFFICE_RELATIONSHIPS}/officeDocument" Target="${target}"/></Relationships>`,
});

/**
 * The parts of a workbook whose worksheets (named S1, S2, ...) are `sheets`,
 * each a whole worksheet part; `workbookExtra` goes after the sheet list.
 */
export function workbookParts(sheets: string[], workbookExtra = ''): RawEntry[] {
  const names = sheets.map((_, i) => `xl/worksheets/sheet${i + 1}.xml`);
  return [
    contentTypes([
      [
        'xl/workbook.xml',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
      ],
      ...names.map((name): [string, string] => [
        name,
        'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
      ]),
    ]),
    packageRels('xl/workbook.xml'),
    {
      name: 'xl/workbook.xml',
      content: `${XML}<workbook xmlns="${SPREADSHEET}" xmlns:r="${OFFICE_RELATIONSHIPS}"><sheets>${sheets
        .map((_, i) => `<sheet name="S${i + 1}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
        .join('')}</sheets>${workbookExtra}</workbook>`,
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      content: `${XML}<Relationships xmlns="${PACKAGE_RELATIONSHIPS}">${sheets
        .map(
          (_, i) =>
            `<Relationship Id="rId${i + 1}" Type="${OFFICE_RELATIONSHIPS}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`,
        )
        .join('')}</Relationships>`,
    },
    ...sheets.map((content, i) => ({ name: names[i], content })),
  ];
}

/** The parts of a one-sheet workbook whose sheet holds `inner`. */
export const oneSheet = (inner: string, workbookExtra = ''): RawEntry[] =>
  workbookParts([worksheet(inner)], workbookExtra);

/** The parts of a document whose body holds `body`. */
export function documentParts(body: string, prolog = ''): RawEntry[] {
  return [
    contentTypes([
      [
        'word/document.xml',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
      ],
    ]),
    packageRels('word/document.xml'),
    {
      name: 'word/document.xml',
      content: `${XML}${prolog}<w:document xmlns:w="${WORD}"><w:body>${body}</w:body></w:document>`,
    },
  ];
}

/** The same document with its whole `word/document.xml` given. */
export function documentWithPart(documentXml: string): RawEntry[] {
  const parts = documentParts('');
  return [...parts.slice(0, 2), { name: 'word/document.xml', content: documentXml }];
}
