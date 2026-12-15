/**
 * A folder of deliberately broken files (guard D of the fifth review): each
 * a sound workbook or document with one fault Excel or Word would repair or
 * refuse, and what the validator must say about it. Built here rather than
 * kept as files, so each fault is written down next to its name; the sound
 * ones they start from are `soundWorkbook` and `soundDocument`.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { documentParts, worksheet, workbookParts } from './packages';
import { tableBook } from './table-book';
import { buildZip, type RawEntry } from './zip';
import { must } from '../../helpers';

export interface BrokenFile {
  /** what is wrong, as a person would say it */
  fault: string;
  file: Buffer;
  /** a part of the message the validator gives for it */
  found: string;
}

const SHEET = 'xl/worksheets/sheet1.xml';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

/** The sound workbook: Table1 on A1:B5 of S1 (header Name, Amt; three rows; totals). */
export const soundWorkbook = (): Buffer => tableBook();

/** The sound two-sheet workbook, for faults of the sheet list. */
export const soundTwoSheets = (): Buffer =>
  buildZip(workbookParts([worksheet('<sheetData/>'), worksheet('<sheetData/>')]));

async function changed(
  file: Buffer,
  part: string,
  edit: (xml: string) => string,
  more: RawEntry[] = [],
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(file);
  const xml = await must(zip.file(part), part).async('string');
  const next = edit(xml);
  if (next === xml) throw new Error(`the fault was not put in ${part}`);
  zip.file(part, next);
  for (const entry of more) zip.file(entry.name, entry.content);
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** A real workbook with a styles part (Excel's own), for faults of the formats. */
const styled = (edit: (xml: string) => string) =>
  changed(
    readFileSync(join(__dirname, '../../fixtures/real/xlsx/Formatting.xlsx')),
    'xl/styles.xml',
    edit,
  );

const sheet = (edit: (xml: string) => string, more: RawEntry[] = []) =>
  changed(soundWorkbook(), SHEET, edit, more);
const book = (edit: (xml: string) => string) => changed(soundTwoSheets(), 'xl/workbook.xml', edit);
const beforeTables = (xml: string, inserted: string) =>
  xml.replace('<tableParts', `${inserted}<tableParts`);

/** The sound document: one paragraph, a footnote, a comment and a section's header, all present. */
export function soundDocument(
  broken: Partial<Record<'body' | 'footnotes' | 'comments' | 'rels', string>> = {},
): Buffer {
  const body =
    broken.body ??
    '<w:p><w:r><w:t>Text</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:commentRangeStart w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rH"/></w:sectPr>';
  const parts = documentParts(body).map((entry) =>
    entry.name === 'word/document.xml'
      ? {
          ...entry,
          content: String(entry.content).replace(
            '<w:document ',
            `<w:document xmlns:r="${OFFICE}" `,
          ),
        }
      : entry.name === '[Content_Types].xml'
        ? {
            ...entry,
            content: String(entry.content).replace(
              '</Types>',
              ['footnotes', 'comments', 'header1']
                .map(
                  (part) =>
                    `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${part === 'header1' ? 'header' : part}+xml"/>`,
                )
                .join('') + '</Types>',
            ),
          }
        : entry,
  );
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  parts.push(
    {
      name: 'word/_rels/document.xml.rels',
      content:
        broken.rels ??
        `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${RELS}"><Relationship Id="rF" Type="${OFFICE}/footnotes" Target="footnotes.xml"/><Relationship Id="rC" Type="${OFFICE}/comments" Target="comments.xml"/><Relationship Id="rH" Type="${OFFICE}/header" Target="header1.xml"/></Relationships>`,
    },
    {
      name: 'word/footnotes.xml',
      content:
        broken.footnotes ??
        `<w:footnotes ${W}><w:footnote w:id="1"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:footnote></w:footnotes>`,
    },
    {
      name: 'word/comments.xml',
      content:
        broken.comments ??
        `<w:comments ${W}><w:comment w:id="0" w:author="A"><w:p/></w:comment></w:comments>`,
    },
    { name: 'word/header1.xml', content: `<w:hdr ${W}><w:p/></w:hdr>` },
  );
  return buildZip(parts);
}

export async function brokenFiles(): Promise<BrokenFile[]> {
  const table = await JSZip.loadAsync(soundWorkbook());
  const tableXml = await must(table.file('xl/tables/table1.xml'), 'the table').async('string');
  return [
    // the cells
    {
      fault: 'a cell outside its row',
      file: await sheet((x) => x.replace('<c r="A2"', '<c r="A9"')),
      found: 'S1!A9: in row 2',
    },
    {
      fault: 'rows out of order',
      file: await sheet((x) => x.replace('<row r="2"', '<row r="20"')),
      found: 'out of order',
    },
    {
      fault: 'a row twice',
      file: await sheet((x) => x.replace('<row r="3"', '<row r="2"')),
      found: 'row 2: twice',
    },
    {
      fault: 'cells out of order in a row',
      file: await sheet((x) =>
        x.replace(/(<c r="A2"[\s\S]*?<\/c>)(<c r="B2"[\s\S]*?<\/c>)/, '$2$1'),
      ),
      found: 'out of order in its row',
    },
    {
      fault: 'a cell address that is not one',
      file: await sheet((x) => x.replace('<c r="A2"', '<c r="A0"')),
      found: 'in row 2',
    },
    {
      fault: 'a shared string that is not in the table',
      file: await sheet((x) =>
        x.replace(/<c r="A2"[^>]*>[\s\S]*?<\/c>/, '<c r="A2" t="s"><v>999</v></c>'),
      ),
      found: 'shared string 999',
    },
    {
      fault: 'a style that is not in the styles',
      file: await sheet((x) => x.replace('<c r="A2"', '<c r="A2" s="999"')),
      found: 'style s="999"',
    },
    {
      fault: 'a number cell holding text',
      file: await sheet((x) =>
        x.replace(/<c r="B2"[^>]*>[\s\S]*?<\/c>/, '<c r="B2"><v>abc</v></c>'),
      ),
      found: 'a number cell holds “abc”',
    },
    {
      fault: 'an array formula past the last row',
      file: await sheet((x) => x.replace('<f>SUBTOTAL', '<f t="array" ref="B5:B1048577">SUBTOTAL')),
      found: 'does not start at it',
    },
    {
      fault: 'a formula of a type Excel does not know',
      file: await sheet((x) => x.replace('<f>SUBTOTAL', '<f t="arrayQ" ref="B5">SUBTOTAL')),
      found: 'its formula is of the type “arrayQ”, which Excel does not know',
    },
    {
      fault: '#REF! in a cell formula',
      file: await sheet((x) => x.replace('SUBTOTAL(109,Table1[Amt])', '#REF!+1')),
      found: '#REF! in its formula',
    },
    {
      fault: 'a structured reference to a column the table has not',
      file: await sheet((x) => x.replace('Table1[Amt]', 'Table1[Nope]')),
      found: 'names no column of Table1',
    },
    // the sheet
    {
      fault: 'overlapping merges',
      file: await sheet((x) =>
        beforeTables(
          x,
          '<mergeCells count="2"><mergeCell ref="D1:E2"/><mergeCell ref="E2:F3"/></mergeCells>',
        ),
      ),
      found: 'overlaps another',
    },
    {
      fault: 'elements out of the schema’s order',
      file: await sheet((x) =>
        x.replace(
          '</worksheet>',
          '<mergeCells count="1"><mergeCell ref="D1:E2"/></mergeCells></worksheet>',
        ),
      ),
      found: 'out of the order the schema requires',
    },
    {
      fault: 'a rule format that is not in the styles',
      file: await sheet((x) =>
        beforeTables(
          x,
          '<conditionalFormatting sqref="A1"><cfRule type="cellIs" dxfId="42" priority="1" operator="greaterThan"><formula>1</formula></cfRule></conditionalFormatting>',
        ),
      ),
      found: 'dxfId="42"',
    },
    {
      fault: 'a link on a cell that is not one',
      file: await sheet((x) =>
        beforeTables(x, '<hyperlinks><hyperlink ref="ZZZZ1" location="S1!A1"/></hyperlinks>'),
      ),
      found: '“ZZZZ1” is not a cell',
    },
    // the tables
    {
      fault: 'a table header that is not its column’s name',
      file: await changed(soundWorkbook(), 'xl/tables/table1.xml', (x) =>
        x.replace('name="Amt"', 'name="Amount"'),
      ),
      found: 'column “Amount” has the header cell “Amt”',
    },
    {
      fault: 'a formula that names a table there is not',
      file: await sheet((x) => x.replace('Table1[Amt]', 'Table9[Amt]')),
      found: 'Table9[Amt] names no table',
    },
    {
      fault: 'a table column with no header cell',
      file: await sheet((x) => x.replace('<c r="B1" t="inlineStr"><is><t>Amt</t></is></c>', '')),
      found: 'column “Amt” has no header cell (B1)',
    },
    {
      fault: 'a table whose range is not on its cells',
      file: await changed(soundWorkbook(), 'xl/tables/table1.xml', (x) =>
        x
          .replace('ref="A1:B5"', 'ref="B1:C5"')
          .replace('<autoFilter ref="A1:B4"/>', '<autoFilter ref="B1:C4"/>'),
      ),
      found: 'column “Amt” has no header cell (C1)',
    },
    {
      fault: 'two tables of one name, over each other',
      file: await sheet(
        (x) =>
          x.replace(
            '<tableParts count="1"><tablePart r:id="rT"/></tableParts>',
            '<tableParts count="2"><tablePart r:id="rT"/><tablePart r:id="rT2"/></tableParts>',
          ),
        [
          { name: 'xl/tables/table2.xml', content: tableXml.replace('id="1"', 'id="2"') },
          {
            name: 'xl/worksheets/_rels/sheet1.xml.rels',
            content: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${RELS}"><Relationship Id="rT" Type="${OFFICE}/table" Target="../tables/table1.xml"/><Relationship Id="rT2" Type="${OFFICE}/table" Target="../tables/table2.xml"/></Relationships>`,
          },
        ],
      ),
      found: 'two tables are named “Table1”',
    },
    // the workbook
    {
      fault: 'two sheets of one name',
      file: await book((x) => x.replace('name="S2"', 'name="S1"')),
      found: 'two sheets are named “S1”',
    },
    {
      fault: 'two sheets of one id',
      file: await book((x) => x.replace('sheetId="2"', 'sheetId="1"')),
      found: 'two sheets have the id 1',
    },
    {
      fault: 'a sheet part the workbook does not list',
      file: await book((x) => x.replace(/<sheet name="S2"[^>]*\/>/, '')),
      found: 'is in no sheet of the workbook',
    },
    {
      fault: 'a name for a sheet there is not',
      file: await book((x) =>
        x.replace(
          '</sheets>',
          '</sheets><definedNames><definedName name="X" localSheetId="7">S1!$A$1</definedName></definedNames>',
        ),
      ),
      found: 'belongs to sheet 7',
    },
    {
      fault: 'two names alike in one scope',
      file: await book((x) =>
        x.replace(
          '</sheets>',
          '</sheets><definedNames><definedName name="X">S1!$A$1</definedName><definedName name="x">S1!$A$2</definedName></definedNames>',
        ),
      ),
      found: 'two names are “x” in the workbook',
    },
    {
      fault: 'two notes on one cell',
      file: await changed(
        soundWorkbook(),
        '[Content_Types].xml',
        (x) =>
          x.replace(
            '</Types>',
            '<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/></Types>',
          ),

        [
          {
            name: 'xl/comments1.xml',
            content: `<?xml version="1.0" encoding="UTF-8"?><comments xmlns="${MAIN}"><authors><author>a</author></authors><commentList><comment ref="A2" authorId="0"><text><t>one</t></text></comment><comment ref="A2" authorId="0"><text><t>two</t></text></comment></commentList></comments>`,
          },
          {
            name: 'xl/worksheets/_rels/sheet1.xml.rels',
            content: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${RELS}"><Relationship Id="rT" Type="${OFFICE}/table" Target="../tables/table1.xml"/><Relationship Id="rC" Type="${OFFICE}/comments" Target="../comments1.xml"/></Relationships>`,
          },
        ],
      ),
      found: 'two notes are on A2',
    },
    {
      fault: 'a name referring to a sheet there is not',
      file: await book((x) =>
        x.replace(
          '</sheets>',
          '</sheets><definedNames><definedName name="X">Nope!$A$1</definedName></definedNames>',
        ),
      ),
      found: 'refers to a sheet “nope”',
    },
    {
      fault: 'a sheet of the wrong content type',
      file: await changed(soundTwoSheets(), '[Content_Types].xml', (x) =>
        x.replace(
          /(PartName="\/xl\/worksheets\/sheet1.xml" ContentType=")[^"]*/,
          '$1application/xml',
        ),
      ),
      found: 'not a worksheet',
    },
    {
      fault: 'a relationship to a part that is not there',
      file: await changed(soundWorkbook(), 'xl/worksheets/_rels/sheet1.xml.rels', (x) =>
        x.replace('../tables/table1.xml', '../tables/table9.xml'),
      ),
      found: 'which is not there',
    },
    // Word
    {
      fault: 'a footnote reference to no footnote',
      file: soundDocument({
        footnotes:
          '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
      }),
      found: 'the footnote 1 it refers to',
    },
    {
      fault: 'a comment reference to no comment',
      file: soundDocument({
        comments:
          '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
      }),
      found: 'the comment 0 it refers to',
    },
    {
      fault: 'two comments of one number',
      file: soundDocument({
        comments:
          '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="0" w:author="A"><w:p/></w:comment><w:comment w:id="0" w:author="A"><w:p/></w:comment></w:comments>',
      }),
      found: 'two comments are numbered 0',
    },
    {
      fault: 'a section with two default headers',
      file: soundDocument({
        body: '<w:p/><w:sectPr><w:headerReference w:type="default" r:id="rH"/><w:headerReference w:type="default" r:id="rH"/></w:sectPr>',
      }),
      found: 'a section has two default headers',
    },
    {
      fault: 'a section header that points at the footnotes',
      file: soundDocument({
        body: '<w:p/><w:sectPr><w:headerReference w:type="default" r:id="rF"/></w:sectPr>',
      }),
      found: "a section's header “rF” points at a footnotes",
    },
    {
      fault: 'a section header with no relationship',
      file: soundDocument({
        body: '<w:p/><w:sectPr><w:headerReference w:type="default" r:id="rX"/></w:sectPr>',
      }),
      found: 'the relationship “rX” it uses is not in its relationships',
    },
    // the formats and the column definitions (round 11: what the sweep's mutations made and Excel repairs)
    {
      fault: 'two column definitions over one column',
      file: await sheet((x) =>
        x.replace(
          '<sheetData>',
          '<cols><col min="1" max="2" width="9"/><col min="2" max="2" width="20"/></cols><sheetData>',
        ),
      ),
      found: 'the column definitions overlap at columns 2 to 2',
    },
    {
      fault: 'a column definition that is no run of columns',
      file: await sheet((x) =>
        x.replace('<sheetData>', '<cols><col min="3" max="2" width="9"/></cols><sheetData>'),
      ),
      found: 'the column definition 3:2 is not a run of columns',
    },
    {
      fault: 'a cell format whose font the styles do not have',
      file: await styled((x) =>
        x.replace('<xf numFmtId="0" fontId="1"', '<xf numFmtId="0" fontId="99"'),
      ),
      found: 'fontId="99", which the styles do not have',
    },
    {
      fault: 'a cell format whose named style the styles do not have',
      file: await styled((x) =>
        x.replace(
          '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0"',
          '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="7"',
        ),
      ),
      found: 'xfId="7", which the styles do not have',
    },
    {
      fault: 'a cell format whose number format the styles do not define',
      file: await styled((x) => x.replace('<numFmt numFmtId="165" formatCode="yyyy/mm/dd"/>', '')),
      found: 'the number format 165, which the styles do not define',
    },
  ];
}
