/**
 * Row edits on what real files hold, each rebuilt here as a minimal fixture
 * (the real files cannot be in the repository; the real-file check, run r17,
 * found them):
 *
 * - F2: a sheet whose text holds characters of more than one byte before its
 *   extension list. The edits that move the x14 rules' ranges were placed by
 *   character, into a text whose offsets are bytes, so each landed early, in
 *   the middle of the rule before it, and the writer's own check called the
 *   file damaged (OPRED Unreasonable costs tool, Antenatal screening template,
 *   Statutory Biodiversity Metric).
 * - F3: embedded objects and form controls listed inside
 *   `mc:AlternateContent`, as Excel 2010 and later write them: the anchors were
 *   read from one slice running from the first list to the last, which is not
 *   balanced XML there, so every row insert was refused (Enron Sweetwater
 *   breakeven, IMCan gas bench).
 * - F4: a hyperlink to a web address holding `&`: the diff put the address
 *   back into the sheet it compares without escaping it, and then could not
 *   read that sheet (Investment Assessment Criteria, PES).
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { columnAttributes, withColumnAttributes } from '../../src/engine/xlsx/col-attributes';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { must } from '../helpers';
import { itemParts, itemWorkbook } from './builders/items';
import { worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

async function part(buffer: Buffer, path: string): Promise<string> {
  return must((await JSZip.loadAsync(buffer)).file(path), path).async('string');
}

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';

/** Rows 1 to 6, text of two- and three-byte characters in column A. */
const ROWS = [
  ['Coût £', 1],
  ['Prüfung', 2],
  ['naïve – “quoted”', 3],
  ['€ 4', 4],
  ['ß', 5],
  ['end', 6],
];

describe('F2: the x14 rules of a sheet whose text is not all ASCII', () => {
  // as the OPRED tool writes them: a list validation on two ranges, its source a range on the
  // sheet, and an x14 conditional format whose formula reads its own row
  const EXTENSIONS =
    `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="containsText" priority="1" operator="containsText" id="{00000000-0000-0000-0000-000000000001}"><xm:f>NOT(ISERROR(SEARCH("ü",$A3)))</xm:f><x14:dxf/></x14:cfRule><xm:sqref>A3:A5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>` +
    `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:dataValidations count="2"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>S!$B$1:$B$6</xm:f></x14:formula1><xm:sqref>C2 C4:D5</xm:sqref></x14:dataValidation><x14:dataValidation type="list"><x14:formula1><xm:f>S!$A$1:$A$6</xm:f></x14:formula1><xm:sqref>E6</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>`;
  const buf = itemWorkbook({ sheets: [{ name: 'S', rows: ROWS, tail: EXTENSIONS }] });

  it('moves each rule’s ranges and formulas in place when a row is inserted', async () => {
    const out = await applyEditsDetailed(buf, [{ kind: 'insertRow', sheet: 'S', row: 3 }]);
    expect(out.writer).toBe('patch');
    const sheet = await part(out.buffer, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain(
      '<xm:f>NOT(ISERROR(SEARCH(&quot;ü&quot;,$A4)))</xm:f><x14:dxf/></x14:cfRule><xm:sqref>A4:A6</xm:sqref>',
    );
    expect(sheet).toContain(
      '<xm:f>S!$B$1:$B$7</xm:f></x14:formula1><xm:sqref>C2 C5:D6</xm:sqref></x14:dataValidation>',
    );
    expect(sheet).toContain('<xm:f>S!$A$1:$A$7</xm:f></x14:formula1><xm:sqref>E7</xm:sqref>');
    // and the file reads back with its text as it was
    const model = await parseXlsx(out.buffer);
    expect(model.sheets[0].cells['4:1']?.value).toBe('naïve – “quoted”');
  });

  it('keeps the lists whole when a row is deleted', async () => {
    const out = await applyEditsDetailed(buf, [{ kind: 'deleteRow', sheet: 'S', row: 6 }]);
    expect(out.writer).toBe('patch');
    const sheet = await part(out.buffer, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<x14:dataValidations count="1">');
    expect(sheet).toContain('<xm:f>S!$B$1:$B$5</xm:f></x14:formula1><xm:sqref>C2 C4:D5</xm:sqref>');
    expect(sheet).not.toContain('<xm:sqref>E6</xm:sqref>');
  });

  it('compares the moved rules in the diff as unchanged', async () => {
    const out = await applyEditsDetailed(buf, [{ kind: 'insertRow', sheet: 'S', row: 3 }]);
    const diff = diffWorkbooks(await parseXlsx(buf), await parseXlsx(out.buffer));
    expect(diff.alsoDifferent ?? []).toEqual([]);
  });
});

/** An anchor corner, as Excel writes one in a control or object. */
const corner = (tag: string, col: number, row: number, offset: number): string =>
  `<${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${offset}</xdr:rowOff></${tag}>`;

/** The rows of every anchor corner in a sheet, in order. */
const rowsOf = (sheet: string): number[] =>
  [...sheet.matchAll(/<xdr:row>(\d+)<\/xdr:row>/g)].map((match) => Number(match[1]));

/** An object's or control's anchor from one row to another (0-based). */
const anchor = (from: number, to: number): string =>
  `<anchor moveWithCells="1">${corner('from', 1, from, 5)}${corner('to', 2, to, 0)}</anchor>`;

describe('F3: embedded objects and form controls inside mc:AlternateContent', () => {
  // an object's anchor is in the Choice, its Fallback has none; the controls list is itself in an
  // AlternateContent, here with a Fallback copy that has its anchor too
  const TAIL =
    `<oleObjects xmlns:xdr="${XDR}"><mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x14"><oleObject progId="Word.Document.8" shapeId="1059" r:id="rIdObj"><objectPr defaultSize="0" autoPict="0">${anchor(0, 2)}</objectPr></oleObject></mc:Choice><mc:Fallback><oleObject progId="Word.Document.8" shapeId="1059" r:id="rIdObj"/></mc:Fallback></mc:AlternateContent></oleObjects>` +
    `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x14"><controls xmlns:xdr="${XDR}"><mc:AlternateContent><mc:Choice Requires="x14"><control shapeId="1034" r:id="rIdC1" name="Button 10"><controlPr defaultSize="0" print="0" autoPict="0" macro="[0]!Print">${anchor(3, 4)}</controlPr></control></mc:Choice></mc:AlternateContent></controls></mc:Choice>` +
    `<mc:Fallback><controls xmlns:xdr="${XDR}"><control shapeId="1034" r:id="rIdC1" name="Button 10"><controlPr defaultSize="0" print="0" autoPict="0" macro="[0]!Print">${anchor(3, 4)}</controlPr></control></controls></mc:Fallback></mc:AlternateContent>`;
  const buf = itemWorkbook({ sheets: [{ name: 'S', rows: ROWS, tail: TAIL }] });

  it('moves every anchor, in the Choice and the Fallback, when a row is inserted', async () => {
    const out = await applyEditsDetailed(buf, [{ kind: 'insertRow', sheet: 'S', row: 2 }]);
    expect(out.writer).toBe('patch');
    const sheet = await part(out.buffer, 'xl/worksheets/sheet1.xml');
    // the object from row 1 (kept) to row 3 (now 4); the control on rows 4 to 5, in both copies
    expect(rowsOf(sheet)).toEqual([0, 3, 4, 5, 4, 5]);
    expect(sheet).toContain('<mc:Fallback><oleObject progId="Word.Document.8"');
  });

  it('moves a corner on a deleted row to the top of the next row', async () => {
    const out = await applyEditsDetailed(buf, [{ kind: 'deleteRow', sheet: 'S', row: 4 }]);
    expect(out.writer).toBe('patch');
    const sheet = await part(out.buffer, 'xl/worksheets/sheet1.xml');
    expect(rowsOf(sheet)).toEqual([0, 2, 3, 3, 3, 3]);
  });
});

describe('F4: a hyperlink to a web address holding &', () => {
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const URL = 'https://example.org/page?a=1&amp;b=%3D%3D&amp;c=&lt;x&gt;&amp;d=&quot;q&quot;';
  const entries = itemParts({
    sheets: [
      {
        name: 'S',
        rows: ROWS,
        tail: '<hyperlinks><hyperlink ref="A5" r:id="rIdLink" display="Guidance"/></hyperlinks>',
      },
    ],
  });
  entries.push({
    name: 'xl/worksheets/_rels/sheet1.xml.rels',
    content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdLink" Type="${R}/hyperlink" Target="${URL}" TargetMode="External"/></Relationships>`,
  });
  const buf = buildZip(entries);

  it('diffs a file with moved rows and says the link moved with its cell', async () => {
    const out = await applyEditsDetailed(buf, [{ kind: 'insertRow', sheet: 'S', row: 2 }]);
    expect(out.writer).toBe('patch');
    expect(await part(out.buffer, 'xl/worksheets/sheet1.xml')).toContain(
      '<hyperlink ref="A6" r:id="rIdLink"',
    );
    const diff = diffWorkbooks(await parseXlsx(buf), await parseXlsx(out.buffer));
    // the link followed its row: nothing to say about it
    expect(diff.alsoDifferent ?? []).toEqual([]);
  });

  it('still sees a link whose address changed', async () => {
    const out = await applyEditsDetailed(buf, [{ kind: 'insertRow', sheet: 'S', row: 2 }]);
    const zip = await JSZip.loadAsync(out.buffer);
    const rels = await must(zip.file('xl/worksheets/_rels/sheet1.xml.rels'), 'rels').async(
      'string',
    );
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', rels.replace('b=%3D%3D', 'b=%3D'));
    const changed = await zip.generateAsync({ type: 'nodebuffer' });
    const diff = diffWorkbooks(await parseXlsx(buf), await parseXlsx(changed));
    expect((diff.alsoDifferent ?? []).join('\n')).toMatch(/link/i);
  });
});

/** A workbook with a note on B2 whose author is written with a quote, its tag as `commentTag`. */
function quotedAuthor(commentTag: string): Buffer {
  const entries = itemParts({ sheets: [{ name: 'S', rows: ROWS, notes: { B2: 'Check' } }] });
  const comments = must(
    entries.find((entry) => entry.name === 'xl/comments1.xml'),
    'the comments part',
  );
  comments.content = String(comments.content)
    .replace('<author>Tester</author>', '<author>Ann "AJ" Lee &amp; Co</author>')
    .replace('<comment ref="B2" authorId="0">', commentTag);
  return buildZip(entries);
}

describe('values put back into XML are escaped (the audit after F4)', () => {
  it('moves a hyperlink to a place on a sheet named with &, its range and place in one tag', async () => {
    const buf = itemWorkbook({
      sheets: [
        {
          name: 'R&D',
          rows: ROWS,
          tail: `<hyperlinks><hyperlink ref="A5" location="'R&amp;D'!B5" display="Five"/></hyperlinks>`,
        },
      ],
    });
    const out = await applyEditsDetailed(buf, [{ kind: 'insertRow', sheet: 'R&D', row: 2 }]);
    expect(out.writer).toBe('patch');
    expect(await part(out.buffer, 'xl/worksheets/sheet1.xml')).toContain(
      `<hyperlink ref="A6" location="'R&amp;D'!B6" display="Five"/>`,
    );
  });

  it('compares notes whose author is written with a quote as another save writes them', async () => {
    // the same note, its attributes in another order: nothing differs
    const diff = diffWorkbooks(
      await parseXlsx(quotedAuthor('<comment ref="B2" authorId="0" shapeId="0">')),
      await parseXlsx(quotedAuthor('<comment shapeId="0" authorId="0" ref="B2">')),
    );
    expect(diff.alsoDifferent ?? []).toEqual([]);
  });

  it('writes a column’s settings again as the file has them, not escaped twice', () => {
    // the merge writes <cols> again from each column's settings when columns move
    const xml = worksheet(
      '<cols><col min="1" max="2" width="20" customWidth="1" t:note="a &amp; b" xmlns:t="urn:t"/></cols>' +
        '<sheetData/>',
    );
    const written = must(withColumnAttributes(xml, columnAttributes(xml)), 'the <cols>');
    expect(written).toContain('t:note="a &amp; b"');
    expect(written).not.toContain('&amp;amp;');
  });
});
