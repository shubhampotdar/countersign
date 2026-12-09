/**
 * Word redlines of documents whose tables were deleted, inserted or edited:
 * accepting every change must give the draft, rejecting every change the
 * starting point, and the revisions must say which rows and words changed.
 */
import { Document, Packer, Paragraph, Table, TableCell, TableRow } from 'docx';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseDocx } from '../../src/engine/docx/parse';
import { redlineDocx } from '../../src/engine/docx/redline';
import { must } from '../helpers';
import { rejectAll } from './builders/revisions';

const INTRO = 'Rent is payable on the first day of each month as scheduled below.';
const CLOSING = 'Late payments bear interest at five percent per year.';
const SCHEDULE = [
  ['Year', 'Annual rent'],
  ['2027', '$52.00'],
  ['2028', '$53.56'],
];

/** A document of paragraphs and tables (a table is given as rows of cell texts). */
async function document(...content: Array<string | string[][]>): Promise<Buffer> {
  const children = content.map((item) =>
    typeof item === 'string'
      ? new Paragraph(item)
      : new Table({
          rows: item.map(
            (cells) =>
              new TableRow({
                children: cells.map((text) => new TableCell({ children: [new Paragraph(text)] })),
              }),
          ),
        }),
  );
  return Buffer.from(await Packer.toBuffer(new Document({ sections: [{ children }] })));
}

const texts = async (file: Buffer): Promise<string[]> =>
  (await parseDocx(file)).blocks.map((block) => block.text);

async function documentXml(file: Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(file);
  return must(zip.file('word/document.xml'), 'word/document.xml').async('string');
}

/** The redline of base -> head, checked both ways round. */
async function redline(base: Buffer, head: Buffer): Promise<string> {
  const red = await redlineDocx(base, head, 'Elena Park', new Date('2026-12-10T09:00:00Z'));
  expect(await texts(red)).toEqual(await texts(head));
  expect(await texts(await rejectAll(red))).toEqual(await texts(base));
  return documentXml(red);
}

describe('Word redlines of tables', () => {
  it('shows a deleted table as deleted rows, so rejecting the changes brings it back', async () => {
    const xml = await redline(
      await document(INTRO, SCHEDULE, CLOSING),
      await document(INTRO, CLOSING),
    );
    expect(xml.match(/<w:trPr><w:del /g)).toHaveLength(3);
    expect(xml).toContain('<w:delText xml:space="preserve">$53.56</w:delText>');
  });

  it('shows an inserted table as inserted rows, so rejecting the changes removes it', async () => {
    const xml = await redline(
      await document(INTRO, CLOSING),
      await document(INTRO, SCHEDULE, CLOSING),
    );
    expect(xml.match(/<w:trPr><w:ins /g)).toHaveLength(3);
  });

  it('marks only the words that changed in a table whose shape is the same', async () => {
    const raised = SCHEDULE.map((row) => row.map((text) => (text === '$53.56' ? '$54.08' : text)));
    const xml = await redline(
      await document(INTRO, SCHEDULE, CLOSING),
      await document(INTRO, raised, CLOSING),
    );
    expect(xml).not.toMatch(/<w:trPr>/);
    expect(xml).toContain('<w:delText xml:space="preserve">$53.56</w:delText>');
    expect(xml).toMatch(
      /<w:ins [^>]*><w:r>(<w:rPr>.*?<\/w:rPr>)?<w:t xml:space="preserve">\$54\.08</,
    );
  });

  it('shows a table whose rows changed as the old table deleted and the new one inserted', async () => {
    const extended = [...SCHEDULE, ['2029', '$55.17']];
    const xml = await redline(
      await document(INTRO, SCHEDULE, CLOSING),
      await document(INTRO, extended, CLOSING),
    );
    expect(xml.match(/<w:trPr><w:del /g)).toHaveLength(3);
    expect(xml.match(/<w:trPr><w:ins /g)).toHaveLength(4);
  });
});
