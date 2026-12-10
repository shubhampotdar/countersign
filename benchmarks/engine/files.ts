/**
 * Plain workbooks and documents written part by part, zipped with honest
 * headers, for the benchmarks. The tests have their own builders, which can
 * also make every header lie (`tests/engine/builders`); the benchmarks are
 * type-checked with the command line and the server, which do not include the
 * tests, so they keep these few lines of their own.
 */
import { crc32, deflateRawSync } from 'node:zlib';

export interface Part {
  name: string;
  content: Uint8Array | string;
}

const XML = '<?xml version="1.0" encoding="UTF-8"?>';
const PACKAGE_RELATIONSHIPS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const SPREADSHEET = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** 1 January 1980, the earliest date a zip can hold, as DOS packs it. */
const DOS_DATE = 0x21;
const LOCAL = 0x04034b50;
const CENTRAL = 0x02014b50;
const END = 0x06054b50;
const DEFLATED = 8;

function header(fields: [bytes: 2 | 4, value: number][]): Buffer {
  const out = Buffer.alloc(fields.reduce((n, [bytes]) => n + bytes, 0));
  let at = 0;
  for (const [bytes, value] of fields) {
    if (bytes === 2) out.writeUInt16LE(value, at);
    else out.writeUInt32LE(value >>> 0, at);
    at += bytes;
  }
  return out;
}

/** A zip archive of the parts, in order, each deflated. */
export function zip(parts: Part[]): Buffer {
  const locals: Buffer[] = [];
  const centrals: Buffer[] = [];
  let offset = 0;
  for (const part of parts) {
    const content = Buffer.from(part.content);
    const data = deflateRawSync(content);
    const name = Buffer.from(part.name, 'utf8');
    const crc = crc32(content);
    // a name that is not ASCII is marked UTF-8, as the engine requires
    const common: [2 | 4, number][] = [
      [2, name.length === part.name.length ? 0 : 0x0800],
      [2, DEFLATED],
      [2, 0],
      [2, DOS_DATE],
      [4, crc],
      [4, data.length],
      [4, content.length],
      [2, name.length],
    ];
    const local = Buffer.concat([header([[4, LOCAL], [2, 20], ...common, [2, 0]]), name, data]);
    centrals.push(
      Buffer.concat([
        header([
          [4, CENTRAL],
          [2, 20],
          [2, 20],
          ...common,
          [2, 0],
          [2, 0],
          [2, 0],
          [2, 0],
          [4, 0],
          [4, offset],
        ]),
        name,
      ]),
    );
    locals.push(local);
    offset += local.length;
  }
  const central = Buffer.concat(centrals);
  const end = header([
    [4, END],
    [2, 0],
    [2, 0],
    [2, parts.length],
    [2, parts.length],
    [4, central.length],
    [4, offset],
    [2, 0],
  ]);
  return Buffer.concat([...locals, central, end]);
}

/** A sheet's content of one cell, A1 = 1. */
export const ONE_CELL = '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>';

/** A worksheet part around `inner`. */
export const worksheet = (inner: string): string =>
  `${XML}<worksheet xmlns="${SPREADSHEET}">${inner}</worksheet>`;

const contentTypes = (overrides: [string, string][]): Part => ({
  name: '[Content_Types].xml',
  content: `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides
    .map(([part, type]) => `<Override PartName="/${part}" ContentType="${type}"/>`)
    .join('')}</Types>`,
});

const packageRels = (target: string): Part => ({
  name: '_rels/.rels',
  content: `${XML}<Relationships xmlns="${PACKAGE_RELATIONSHIPS}"><Relationship Id="rId1" Type="${OFFICE_RELATIONSHIPS}/officeDocument" Target="${target}"/></Relationships>`,
});

/**
 * The parts of a workbook whose worksheets (named S1, S2, ...) are `sheets`,
 * each a whole worksheet part; `workbookExtra` goes after the sheet list.
 */
export function workbookParts(sheets: string[], workbookExtra = ''): Part[] {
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

/** The parts of a document whose body holds `body`. */
export function documentParts(body: string): Part[] {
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
      content: `${XML}<w:document xmlns:w="${WORD}"><w:body>${body}</w:body></w:document>`,
    },
  ];
}
