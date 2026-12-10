/**
 * Small files the flows build for themselves, written beside the run's data: a workbook whose
 * named range, cell note and validation rule can change (item changes), with a formula the
 * engine cannot recalculate (INDIRECT); and a document with a header, whose second clause can be
 * rewritten, optionally carrying tracked changes.
 */
import { writeFileSync } from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { DATA } from './harness';

export interface RentBook {
  /** the note on the rent cell, B1 */
  note: string;
  /** what the named range `Rent` points at */
  rentRange: string;
  /** the choices the validation on B3 allows */
  choices: string;
  /** the base rent in B1 (1000 when left out); B2 is saved doubled, as a spreadsheet saves it */
  rent?: number;
}

export const RENT_BOOK: RentBook = {
  note: 'Monthly, in euros',
  rentRange: 'Rent!$B$1',
  choices: 'Yes,No',
};

/** Writes the rent workbook as `name` and returns its path. */
export async function rentWorkbook(name: string, book: RentBook): Promise<string> {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Rent');
  sheet.getCell('A1').value = 'Base rent';
  const rent = book.rent ?? 1000;
  sheet.getCell('B1').value = rent;
  sheet.getCell('B1').note = book.note;
  sheet.getCell('A2').value = 'Doubled';
  // INDIRECT hides its input from the dependency graph: a change to B1 leaves it not recalculated
  sheet.getCell('B2').value = { formula: 'INDIRECT("B1")*2', result: rent * 2 };
  sheet.getCell('A3').value = 'Approved';
  sheet.getCell('B3').value = 'Yes';
  sheet.getCell('B3').dataValidation = {
    type: 'list',
    allowBlank: true,
    formulae: [`"${book.choices}"`],
  };
  workbook.definedNames.add(book.rentRange, 'Rent');
  const out = path.join(DATA, name);
  await workbook.xlsx.writeFile(out);
  return out;
}

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

export interface LeaseDoc {
  header: string;
  /** the second clause, which both sides of a conflict rewrite */
  clause: string;
  /** a paragraph inserted as a tracked change, by Lee */
  tracked?: string;
}

export const LEASE_DOC: LeaseDoc = {
  header: 'Draft for discussion',
  clause: '2. Rent: the Tenant pays 1,000 euros each month.',
};

/** Writes the lease document as `name` and returns its path. */
export async function leaseDocument(name: string, doc: LeaseDoc): Promise<string> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>`,
  );
  zip.file(
    '_rels/.rels',
    `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.file(
    'word/_rels/document.xml.rels',
    `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>`,
  );
  zip.file('word/header1.xml', `${XML}<w:hdr xmlns:w="${W}">${para(doc.header)}</w:hdr>`);
  const tracked = doc.tracked
    ? `<w:p><w:ins w:id="1" w:author="Lee" w:date="2026-12-01T09:00:00Z"><w:r><w:t>${doc.tracked}</w:t></w:r></w:ins></w:p>`
    : '';
  const body =
    para('1. Parties: Harbor Way LLC and the Tenant.') +
    para(doc.clause) +
    para('3. Term: twelve months.') +
    tracked +
    `<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/></w:sectPr>`;
  zip.file(
    'word/document.xml',
    `${XML}<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`,
  );
  const out = path.join(DATA, name);
  writeFileSync(out, await zip.generateAsync({ type: 'nodebuffer' }));
  return out;
}
