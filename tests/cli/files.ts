/**
 * What the command-line tests share: a folder of their own for the files
 * they make, versions made from the real fixtures with the engine's own
 * edits, and an Output that keeps what a command printed.
 */
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import JSZip from 'jszip';
import { afterAll } from 'vitest';
import type { Output } from '../../src/cli/main';
import {
  applyEdits,
  applyParagraphEdits,
  type CellEdit,
  type ParagraphEdit,
} from '../../src/engine';

export const REAL = join(__dirname, '../fixtures/real');

export function real(path: string): Buffer {
  return readFileSync(join(REAL, path));
}

/** A folder removed after the test file's tests. */
export function scratchFolder(): string {
  const folder = mkdtempSync(join(tmpdir(), 'countersign-cli-'));
  afterAll(() => rmSync(folder, { recursive: true, force: true }));
  return folder;
}

export function put(folder: string, name: string, bytes: Buffer | string): string {
  const path = join(folder, name);
  writeFileSync(path, bytes);
  return path;
}

export const workbook = (base: Buffer, edits: CellEdit[]): Promise<Buffer> =>
  applyEdits(base, edits);
export const document = (base: Buffer, edits: ParagraphEdit[]): Promise<Buffer> =>
  applyParagraphEdits(base, edits);

export interface Captured extends Output {
  stdout: string[];
  stderr: string[];
  /** everything printed, in one string per stream */
  text(): { out: string; err: string };
}

export function captured(cwd?: string): Captured {
  const stdout: string[] = [];
  const stderr: string[] = [];
  return {
    stdout,
    stderr,
    cwd,
    out: (line) => stdout.push(line),
    err: (line) => stderr.push(line),
    text: () => ({ out: stdout.join('\n'), err: stderr.join('\n') }),
  };
}

const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const inlineText = (at: string, value: string): string =>
  `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`;
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

/**
 * A one-sheet workbook (S1) with an Excel table, Table1, on columns `first`
 * and the next, whose totals cell is SUBTOTAL(109,Table1[Amt]), and a note
 * in the cell right of it two columns over. `first` "B" is the book with a
 * column inserted at A; "inside", with a column inserted at B, inside the
 * table, which Excel makes a table column of its own ("Note"); "after", with
 * a column "Note" added to the table after Amt, at C; "calc", with a column
 * "Twice" inserted at B, inside the table, calculated as C2*2 (by address).
 */
export function tableWorkbook(
  note: string,
  first: 'A' | 'B' | 'inside' | 'after' | 'calc' = 'A',
): Promise<Buffer> {
  const [a, b, n] =
    first === 'A' || first === 'after'
      ? ['A', 'B', first === 'A' ? 'E' : 'F']
      : first === 'B'
        ? ['B', 'C', 'F']
        : ['A', 'C', 'F'];
  const calc = first === 'calc';
  const inside = first === 'inside' || calc;
  const label = calc ? 'Twice' : 'Note';
  const after = first === 'after';
  const last = after ? 'C' : b;
  const rows = [
    `<row r="1">${inlineText(`${a}1`, 'Name')}${inside ? inlineText('B1', label) : ''}${inlineText(`${b}1`, 'Amt')}${after ? inlineText('C1', 'Note') : ''}${inlineText(`${n}1`, note)}</row>`,
    `<row r="2">${inlineText(`${a}2`, 'a')}${calc ? '<c r="B2"><f>C2*2</f><v>2</v></c>' : inside ? inlineText('B2', 'x') : ''}<c r="${b}2"><v>1</v></c>${after ? inlineText('C2', 'y') : ''}</row>`,
    `<row r="3">${inlineText(`${a}3`, 'Total')}<c r="${b}3"><f>SUBTOTAL(109,Table1[Amt])</f><v>1</v></c></row>`,
  ];
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `${XML_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>`,
  );
  zip.file(
    '_rels/.rels',
    `${XML_HEAD}<Relationships xmlns="${PKG_RELS}"><Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  );
  zip.file(
    'xl/workbook.xml',
    `${XML_HEAD}<workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  );
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `${XML_HEAD}<Relationships xmlns="${PKG_RELS}"><Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
  );
  zip.file(
    'xl/worksheets/sheet1.xml',
    `${XML_HEAD}<worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><sheetData>${rows.join('')}</sheetData><tableParts count="1"><tablePart r:id="rT"/></tableParts></worksheet>`,
  );
  zip.file(
    'xl/worksheets/_rels/sheet1.xml.rels',
    `${XML_HEAD}<Relationships xmlns="${PKG_RELS}"><Relationship Id="rT" Type="${REL_NS}/table" Target="../tables/table1.xml"/></Relationships>`,
  );
  zip.file(
    'xl/tables/table1.xml',
    `${XML_HEAD}<table xmlns="${MAIN_NS}" id="1" name="Table1" displayName="Table1" ref="${a}1:${last}3" totalsRowCount="1"><autoFilter ref="${a}1:${last}2"/><tableColumns count="${inside || after ? 3 : 2}"><tableColumn id="1" name="Name" totalsRowLabel="Total"/>${calc ? '<tableColumn id="3" name="Twice"><calculatedColumnFormula>C2*2</calculatedColumnFormula></tableColumn>' : inside ? '<tableColumn id="3" name="Note"/>' : ''}<tableColumn id="2" name="Amt" totalsRowFunction="sum"/>${after ? '<tableColumn id="3" name="Note"/>' : ''}</tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>`,
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}
