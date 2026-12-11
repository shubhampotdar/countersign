/**
 * The tenth review's must 4: two files a reviewer calls different, which the
 * comparison said were the same ("No changes"). Each pair below is one of the
 * review's (probes t08, t09 and t21), and each says what differs as "also
 * different", in words (xlsx/residue.ts, docx/residue.ts). The mutation guard
 * over every real file is package-complete.test.ts.
 */
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip, type RawEntry } from './builders/zip';

const ROWS =
  '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Rate</t></is></c><c r="B1"><v>5</v></c></row>' +
  '<row r="2"><c r="A2"><v>1</v></c></row><row r="3"><c r="A3"><v>2</v></c></row><row r="4"><c r="A4"><v>3</v></c></row></sheetData>';

/** A two-sheet workbook, its first sheet's inner XML and the workbook's extra XML edited. */
function book(
  edit: (inner: string) => string = (inner) => inner,
  workbookExtra = '',
  extra: RawEntry[] = [],
): Buffer {
  return buildZip([
    ...workbookParts([worksheet(edit(ROWS)), worksheet(ROWS)], workbookExtra),
    ...extra,
  ]);
}

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const linked = (url: string): Buffer =>
  book(
    (inner) =>
      inner.replace(
        '</sheetData>',
        `</sheetData><hyperlinks><hyperlink ref="A1" r:id="rIdH1" xmlns:r="${R}"/></hyperlinks>`,
      ),
    '',
    [
      {
        name: 'xl/worksheets/_rels/sheet1.xml.rels',
        content: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdH1" Type="${R}/hyperlink" Target="${url}" TargetMode="External"/></Relationships>`,
      },
    ],
  );
const titled = (title: string): Buffer =>
  book(undefined, '', [
    {
      name: 'docProps/core.xml',
      content: `<?xml version="1.0" encoding="UTF-8"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>${title}</dc:title></cp:coreProperties>`,
    },
  ]);

const before = (element: string, at: string) => (inner: string) => inner.replace(at, element + at);
const after = (element: string, at: string) => (inner: string) => inner.replace(at, at + element);

const WORKBOOKS: Array<[string, Buffer, Buffer, RegExp]> = [
  [
    'row 3 hidden',
    book(),
    book((x) => x.replace('<row r="3">', '<row r="3" hidden="1">')),
    /^hidden rows on “S1” \(row 3\)$/,
  ],
  [
    'column B hidden',
    book(before('<cols><col min="2" max="2" width="9" customWidth="1"/></cols>', '<sheetData>')),
    book(
      before(
        '<cols><col min="2" max="2" width="9" hidden="1" customWidth="1"/></cols>',
        '<sheetData>',
      ),
    ),
    /^hidden columns on “S1” \(column B\)$/,
  ],
  [
    'panes frozen at A2',
    book(),
    book(
      before(
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>',
        '<sheetData>',
      ),
    ),
    /^the view settings .* on “S1”$/,
  ],
  [
    'the sheet protected',
    book(),
    book(after('<sheetProtection sheet="1" objects="1" scenarios="1"/>', '</sheetData>')),
    /^the sheet protection on “S1”$/,
  ],
  [
    'a footer’s text changed',
    book(after('<headerFooter><oddFooter>&amp;LDraft</oddFooter></headerFooter>', '</sheetData>')),
    book(after('<headerFooter><oddFooter>&amp;LFinal</oddFooter></headerFooter>', '</sheetData>')),
    /^the print header and footer on “S1”$/,
  ],
  [
    'printed landscape',
    book(),
    book(after('<pageSetup orientation="landscape"/>', '</sheetData>')),
    /^the page setup on “S1”$/,
  ],
  [
    'the workbook protected',
    book(),
    book(undefined, '<workbookProtection lockStructure="1"/>'),
    /^the workbook protection of the workbook$/,
  ],
  [
    'calculated by hand',
    book(),
    book(undefined, '<calcPr calcMode="manual"/>'),
    /^the calculation settings .* of the workbook$/,
  ],
  [
    'row 2 taller',
    book(),
    book((x) => x.replace('<row r="2">', '<row r="2" ht="40" customHeight="1">')),
    /^row heights on “S1” \(row 2\)$/,
  ],
  [
    'a filter’s range changed',
    book(after('<autoFilter ref="A1:A3"/>', '</sheetData>')),
    book(after('<autoFilter ref="A1:A4"/>', '</sheetData>')),
    /^the filter on “S1”$/,
  ],
  [
    'a tab colour',
    book(),
    book((x) => `<sheetPr><tabColor rgb="FFFF0000"/></sheetPr>${x}`),
    /^the sheet properties .* on “S1”$/,
  ],
  [
    'row 3 grouped',
    book(),
    book((x) => x.replace('<row r="3">', '<row r="3" outlineLevel="1">')),
    /^grouped rows on “S1” \(row 3\)$/,
  ],
  [
    'a link’s target changed',
    linked('https://example.com/terms-v1'),
    linked('https://example.net/terms-v2'),
    /^the hyperlinks on “S1”$/,
  ],
  [
    'the title changed',
    titled('Final'),
    titled('Draft'),
    /^the document properties \(title, subject, author, keywords\)$/,
  ],
];

describe('two workbooks alike in their cells but one thing are said to differ, in words', () => {
  it('two alike are "No changes"', async () => {
    const diff = xlsxEngine.diff(await xlsxEngine.parse(book()), await xlsxEngine.parse(book()));
    expect(diff.summary).toBe('No changes');
  });

  it.each(WORKBOOKS)('%s', async (_label, a, b, said) => {
    const diff = xlsxEngine.diff(await xlsxEngine.parse(a), await xlsxEngine.parse(b));
    expect(diff.alsoDifferent).toEqual([expect.stringMatching(said)]);
    expect(diff.counts.changes).toBe(1);
  });
});

const DOCS = 'tests/fixtures/real/docx';

async function variant(file: string, part: string, edit: (text: string) => string | Buffer) {
  const zip = await JSZip.loadAsync(readFileSync(`${DOCS}/${file}`));
  const old = (await zip.file(part)?.async('nodebuffer')) ?? Buffer.alloc(0);
  zip.file(part, edit(part.endsWith('.xml') ? old.toString('utf8') : old.toString('latin1')));
  return zip.generateAsync({ type: 'nodebuffer' });
}

const flipped = (text: string): Buffer => {
  const bytes = Buffer.from(text, 'latin1');
  bytes[200] ^= 0xff;
  bytes[bytes.length - 20] ^= 0xff;
  return bytes;
};

const DOCUMENTS: Array<[string, string, string, (text: string) => string | Buffer, RegExp]> = [
  [
    'turned to landscape',
    'SampleDoc.docx',
    'word/document.xml',
    (t) =>
      t.replace(
        '<w:pgSz w:w="11907" w:h="16840" w:code="9"/>',
        '<w:pgSz w:w="16840" w:h="11907" w:orient="landscape" w:code="9"/>',
      ),
    /^the page setup/,
  ],
  [
    'narrower margins',
    'SampleDoc.docx',
    'word/document.xml',
    (t) =>
      t.replace(
        'w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"',
        'w:top="720" w:right="720" w:bottom="720" w:left="720"',
      ),
    /^the page setup/,
  ],
  [
    'a field’s code changed',
    'FieldCodes.docx',
    'word/document.xml',
    (t) => t.replace(' AUTHOR  \\* Upper', ' LASTSAVEDBY  \\* Upper'),
    /^the codes of fields in paragraph 1$/,
  ],
  [
    'a text box’s text changed',
    'WordWithAttachments.docx',
    'word/document.xml',
    (t) => t.replace('dictionary', 'glossary'),
    /^the text in text boxes in paragraph \d+$/,
  ],
  [
    'a comment reworded',
    'testComment.docx',
    'word/comments.xml',
    (t) => t.replace('omment content', 'omment REVISED'),
    /^the comments in paragraph \d+$/,
  ],
  [
    'a picture’s bytes replaced under the same name',
    'VariousPictures.docx',
    'word/media/image2.png',
    flipped,
    /^pictures or embedded objects in paragraph \d+$/,
  ],
];

describe('two documents alike in their text but one thing are said to differ, in words', () => {
  it('a document compared with itself is "No changes"', async () => {
    const bytes = readFileSync(`${DOCS}/SampleDoc.docx`);
    const diff = docxEngine.diff(await docxEngine.parse(bytes), await docxEngine.parse(bytes));
    expect(diff.summary).toBe('No changes');
  });

  it.each(DOCUMENTS)('%s', async (_label, file, part, edit, said) => {
    const a = await docxEngine.parse(readFileSync(`${DOCS}/${file}`));
    const b = await docxEngine.parse(await variant(file, part, edit));
    const diff = docxEngine.diff(a, b);
    expect(diff.alsoDifferent).toEqual([expect.stringMatching(said)]);
    expect(diff.counts.changes).toBe(1);
  });
});
