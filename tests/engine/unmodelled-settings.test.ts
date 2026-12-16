/**
 * What the cell model does not hold, changed only in the draft, reaches the
 * merged file or is named (sixth review, musts 3 and 4, should 6): row
 * heights, hidden rows and row grouping; a hyperlink's target, which lives in
 * the sheet's relationships; the workbook's calculation settings.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { itemParts, type ItemBook } from './builders/items';
import { buildZip } from './builders/zip';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';

type Change = [string, (text: string) => string];

function book(spec: ItemBook, ...changes: Change[]): Buffer {
  const parts = itemParts(spec);
  for (const [name, change] of changes) {
    const part = parts.find((candidate) => candidate.name === name);
    if (part) part.content = change(String(part.content));
    else parts.push({ name, content: change('') });
  }
  return buildZip(parts);
}

async function merged(base: Buffer, main: Buffer, draft: Buffer) {
  const [b, m, d] = await Promise.all([parseXlsx(base), parseXlsx(main), parseXlsx(draft)]);
  const result = xlsxEngine.merge(b, m, d, {});
  expect(result.unresolved).toEqual([]);
  const written = await result.write({ base, main, branch: draft });
  const zip = await JSZip.loadAsync(written.buffer);
  const part = async (name: string): Promise<string> =>
    (await zip.file(name)?.async('string')) ?? '';
  return { lost: written.lost ?? [], part };
}

const SHEET = 'xl/worksheets/sheet1.xml';
const rows = (a1: string): ItemBook => ({
  sheets: [
    {
      name: 'S',
      rows: [
        [a1, 0],
        ['a', 1],
        ['b', 2],
        ['c', 3],
        ['d', 4],
      ],
    },
  ],
});
const rowTags = (xml: string): string[] => xml.match(/<row [^>]*>/g) ?? [];

describe('row attributes', () => {
  const attributes: Change = [
    SHEET,
    (text) =>
      text
        .replace('<row r="2">', '<row r="2" ht="40" customHeight="1">')
        .replace('<row r="3">', '<row r="3" hidden="1">')
        .replace('<row r="4">', '<row r="4" outlineLevel="1">')
        .replace('<row r="5">', '<row r="5" outlineLevel="1">'),
  ];

  it('the draft’s heights, hidden rows and grouping are carried when Main typed a value', async () => {
    const { lost, part } = await merged(
      book(rows('h')),
      book(rows('MAIN')),
      book(rows('h'), attributes),
    );
    expect(lost).toEqual([]);
    const tags = rowTags(await part(SHEET)).join(' ');
    expect(tags).toMatch(/<row r="2"[^>]* ht="40"/);
    expect(tags).toMatch(/<row r="2"[^>]* customHeight="1"/);
    expect(tags).toMatch(/<row r="3"[^>]* hidden="1"/);
    expect(tags).toMatch(/<row r="4"[^>]* outlineLevel="1"/);
    expect(tags).toMatch(/<row r="5"[^>]* outlineLevel="1"/);
  });

  it('they follow their rows when Main inserted a row above', async () => {
    const base = book(rows('h'));
    const main = (await applyEditsDetailed(base, [{ kind: 'insertRow', sheet: 'S', row: 1 }]))
      .buffer;
    const { lost, part } = await merged(base, main, book(rows('h'), attributes));
    expect(lost).toEqual([]);
    const tags = rowTags(await part(SHEET)).join(' ');
    expect(tags).toMatch(/<row r="4"[^>]* hidden="1"/);
    expect(tags).not.toMatch(/<row r="3"[^>]* hidden="1"/);
  });

  it('a row both changed, differently, is named, Main’s kept', async () => {
    const height = (ht: number): Change => [
      SHEET,
      (text) => text.replace('<row r="2">', `<row r="2" ht="${ht}" customHeight="1">`),
    ];
    const { lost, part } = await merged(
      book(rows('h')),
      book(rows('MAIN'), height(30)),
      book(rows('h'), height(40)),
    );
    expect(lost.join('\n')).toMatch(/row 2/);
    expect(rowTags(await part(SHEET)).join(' ')).toMatch(/<row r="2"[^>]* ht="30"/);
  });
});

const linkSpec = (b2: number): ItemBook => ({
  sheets: [
    {
      name: 'S',
      rows: [
        ['link', 1],
        [2, b2],
      ],
      tail: '<hyperlinks><hyperlink ref="A1" r:id="rH"/></hyperlinks>',
    },
  ],
});

const link = (url: string, mode = 'External'): Change => [
  'xl/worksheets/_rels/sheet1.xml.rels',
  () =>
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PR}"><Relationship Id="rH" Type="${R}/hyperlink" Target="${url}" TargetMode="${mode}"/></Relationships>`,
];

const calc = (attributes: string): Change => [
  'xl/workbook.xml',
  (text) => text.replace(/<calcPr[^>]*\/>/, `<calcPr calcId="191029" ${attributes}/>`),
];

const calcSpec = (b1: number): ItemBook => ({ sheets: [{ name: 'S', rows: [[1, b1]] }] });

describe('a hyperlink’s target', () => {
  it('changed in the draft only (in the relationships), it is the draft’s', async () => {
    const { lost, part } = await merged(
      book(linkSpec(3), link('https://old.example/terms')),
      book(linkSpec(99), link('https://old.example/terms')),
      book(linkSpec(3), link('https://new.example/terms-v2')),
    );
    expect(lost).toEqual([]);
    const sheet = await part(SHEET);
    const rels = await part('xl/worksheets/_rels/sheet1.xml.rels');
    const id = /<hyperlink ref="A1" r:id="([^"]+)"/.exec(sheet)?.[1];
    expect(rels).toContain(`Id="${id}"`);
    expect(
      new RegExp(`Id="${id}"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="${id}"`)
        .exec(rels)
        ?.slice(1)
        .join(''),
    ).toBe('https://new.example/terms-v2');
  });

  // the server's twelfth look: only Internal, or no TargetMode, is a part inside the package
  it('written TargetMode="external", changed in the draft only, it is the draft’s web address, unchanged', async () => {
    const { lost, part } = await merged(
      book(linkSpec(3), link('https://old.example/terms', 'external')),
      book(linkSpec(99), link('https://old.example/terms', 'external')),
      book(linkSpec(3), link('https://new.example/terms-v2', 'external')),
    );
    expect(lost).toEqual([]);
    const sheet = await part(SHEET);
    const rels = await part('xl/worksheets/_rels/sheet1.xml.rels');
    const id = /<hyperlink ref="A1" r:id="([^"]+)"/.exec(sheet)?.[1];
    expect(rels).toMatch(
      new RegExp(
        `<Relationship Id="${id}"[^>]*Target="https://new.example/terms-v2" TargetMode="external"/>`,
      ),
    );
  });

  it('changed on both sides, differently, it is named', async () => {
    const { lost } = await merged(
      book(linkSpec(3), link('https://old.example/terms')),
      book(linkSpec(99), link('https://main.example/terms')),
      book(linkSpec(3), link('https://new.example/terms-v2')),
    );
    expect(lost.join('\n')).toMatch(/hyperlink/);
  });
});

describe('the workbook’s calculation settings', () => {
  it.each(['iterate="1" iterateCount="100"', 'fullPrecision="0"', 'calcMode="manual"'])(
    'the draft’s %s is carried',
    async (attributes) => {
      const { lost, part } = await merged(
        book(calcSpec(3), calc('')),
        book(calcSpec(99), calc('')),
        book(calcSpec(3), calc(attributes)),
      );
      expect(lost).toEqual([]);
      const tag = /<calcPr[^>]*>/.exec(await part('xl/workbook.xml'))?.[0] ?? '';
      for (const attribute of attributes.split(' ')) expect(tag).toContain(attribute);
    },
  );
});

/** A workbook linked to another, whose path is in the link part's relationships. */
const linked = (path: string): Change[] => [
  [
    'xl/workbook.xml',
    (text) =>
      text.replace(
        '</sheets>',
        '</sheets><externalReferences><externalReference r:id="rX"/></externalReferences>',
      ),
  ],
  [
    'xl/_rels/workbook.xml.rels',
    (text) =>
      text.replace(
        '</Relationships>',
        `<Relationship Id="rX" Type="${R}/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>`,
      ),
  ],
  [
    'xl/externalLinks/externalLink1.xml',
    () =>
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames><sheetName val="Rates"/></sheetNames></externalBook></externalLink>',
  ],
  [
    'xl/externalLinks/_rels/externalLink1.xml.rels',
    () =>
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/externalLinkPath" Target="${path}" TargetMode="External"/></Relationships>`,
  ],
  [
    '[Content_Types].xml',
    (text) =>
      text.replace(
        '</Types>',
        '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>',
      ),
  ],
];

describe('a linked workbook’s path', () => {
  it('changed in the draft only (in the link’s relationships), it is the draft’s', async () => {
    const { lost, part } = await merged(
      book(calcSpec(3), ...linked('file:///old/rates.xlsx')),
      book(calcSpec(99), ...linked('file:///old/rates.xlsx')),
      book(calcSpec(3), ...linked('file:///new/rates-2027.xlsx')),
    );
    expect(lost).toEqual([]);
    expect(await part('xl/externalLinks/_rels/externalLink1.xml.rels')).toContain(
      'file:///new/rates-2027.xlsx',
    );
  });

  it('changed on both sides, differently, it is named', async () => {
    const { lost } = await merged(
      book(calcSpec(3), ...linked('file:///old/rates.xlsx')),
      book(calcSpec(99), ...linked('file:///main/rates.xlsx')),
      book(calcSpec(3), ...linked('file:///new/rates-2027.xlsx')),
    );
    expect(lost.join('\n')).toMatch(/externalLink1|link/);
  });
});
