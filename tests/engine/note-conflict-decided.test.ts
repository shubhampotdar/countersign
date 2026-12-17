/**
 * A cell note both sides changed, decided for either side, merges and passes
 * its check with nothing named as not carried, beside a value one side typed
 * into a formula's input the engine cannot recalculate (INDIRECT): the
 * browser flow's workbook (scripts/e2e/files.ts rentWorkbook). The value of a
 * formula recalculated every time is Excel's to work out when the file opens,
 * which every written file asks for, so it is no change to carry: the diff
 * already says so, and the merged file's comparison now does too.
 *
 * Each file is written at its own moment, which ExcelJS records as when the
 * file was first saved (docProps/core.xml dcterms:created): two sides that
 * changed only that changed nothing to keep, so nothing is named as unmerged
 * and the merge-time check "Nothing is lost in writing" passes. That the
 * browser flow's files were written in different seconds is what failed it.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { xlsxEngine } from '../../src/engine/xlsx/engine';

interface RentBook {
  note: string;
  rentRange: string;
  choices: string;
  rent?: number;
  /** when the file was first saved, as ExcelJS writes it */
  created?: Date;
  title?: string;
}

/** The flow's workbook: B1 a rent with a note, B2 = INDIRECT("B1")*2 saved recalculated, a list on B3. */
async function rentWorkbook(book: RentBook): Promise<Buffer> {
  const workbook = new ExcelJS.Workbook();
  if (book.created) workbook.created = workbook.modified = book.created;
  if (book.title) workbook.title = book.title;
  const sheet = workbook.addWorksheet('Rent');
  sheet.getCell('A1').value = 'Base rent';
  const rent = book.rent ?? 1000;
  sheet.getCell('B1').value = rent;
  sheet.getCell('B1').note = book.note;
  sheet.getCell('A2').value = 'Doubled';
  sheet.getCell('B2').value = { formula: 'INDIRECT("B1")*2', result: rent * 2 };
  sheet.getCell('A3').value = 'Approved';
  sheet.getCell('B3').value = 'Yes';
  sheet.getCell('B3').dataValidation = {
    type: 'list',
    allowBlank: true,
    formulae: [`"${book.choices}"`],
  };
  workbook.definedNames.add(book.rentRange, 'Rent');
  return Buffer.from(await workbook.xlsx.writeBuffer());
}

const RENT: RentBook = { note: 'Monthly, in euros', rentRange: 'Rent!$B$1', choices: 'Yes,No' };
const DRAFT: RentBook = {
  note: 'Monthly, in euros, before tax',
  rentRange: 'Rent!$B$1:$B$2',
  choices: 'Yes,No,Pending',
  rent: 1100,
};

/** Three moments a second apart, as the flow's files were written. */
const at = (second: number) => new Date(Date.UTC(2026, 11, 15, 18, 28, second));

describe('a cell note both sides changed, decided', () => {
  it.each(['branch', 'main'] as const)('for %s: merged, checked, nothing named', async (side) => {
    const base = await rentWorkbook({ ...RENT, created: at(11) });
    const main = await rentWorkbook({
      ...RENT,
      note: 'Monthly, in euros, after tax',
      created: at(12),
    });
    const draft = await rentWorkbook({ ...DRAFT, created: at(17) });
    const models = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const asked = xlsxEngine.merge(models[0], models[1], models[2], {});
    expect(asked.conflicts.map((conflict) => conflict.kind)).toEqual(['item']);
    const result = xlsxEngine.merge(models[0], models[1], models[2], {
      [asked.conflicts[0].id]: side,
    });
    expect(result.unresolved).toEqual([]);
    const written = await result.write({ base, main, branch: draft });
    expect(written.lost ?? []).toEqual([]);
    const head = await xlsxEngine.parse(written.buffer);
    const check = result.selfCheck(head);
    expect(check.ok).toBe(true);
    expect(check.notCarried ?? []).toEqual([]);
    // what the merge-time check "Nothing is lost in writing" fails on: the merge's verdict, set by its self-check
    expect(head.unmerged ?? []).toEqual([]);
  });
});

describe('when the file was first saved, changed by both sides', () => {
  it('and a title both changed: still named, as the title is', async () => {
    const base = await rentWorkbook({ ...RENT, created: at(11), title: 'Rent' });
    const main = await rentWorkbook({ ...RENT, created: at(12), title: 'Rent (Main)' });
    const draft = await rentWorkbook({ ...RENT, created: at(17), title: 'Rent (draft)' });
    const models = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(models[0], models[1], models[2], {});
    const written = await result.write({ base, main, branch: draft });
    const head = await xlsxEngine.parse(written.buffer);
    result.selfCheck(head);
    expect(head.unmerged?.join(' ')).toContain('docProps/core.xml');
  });
});

/** A real document with its first save at `moment` (docProps/core.xml dcterms:created). */
async function documentSavedAt(moment: Date): Promise<Buffer> {
  const zip = await JSZip.loadAsync(
    readFileSync(join(__dirname, '../fixtures/real/docx/SampleDoc.docx')),
  );
  const core = await zip.file('docProps/core.xml')?.async('string');
  if (!core) throw new Error('the document has its core properties');
  zip.file(
    'docProps/core.xml',
    core.replace(
      /(<dcterms:created\b[^>]*>)[^<]*(<\/dcterms:created>)/,
      `$1${moment.toISOString().replace(/\.\d+Z$/, 'Z')}$2`,
    ),
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('a document whose sides each changed only when it was first saved', () => {
  it('merges with nothing named as lost', async () => {
    const [base, main, draft] = await Promise.all([at(11), at(12), at(17)].map(documentSavedAt));
    const models = await Promise.all([base, main, draft].map((file) => docxEngine.parse(file)));
    const result = docxEngine.merge(models[0], models[1], models[2], {});
    expect(result.conflicts).toEqual([]);
    const written = await result.write({ base, main, branch: draft });
    expect(written.lost ?? []).toEqual([]);
    expect(result.selfCheck(await docxEngine.parse(written.buffer)).ok).toBe(true);
  });
});
