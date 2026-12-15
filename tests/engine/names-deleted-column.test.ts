/**
 * A defined name that names a table column the other side deleted (the
 * twelfth review, must 3) goes through the rule a cell formula does: #REF!
 * in the file, as Excel writes a broken reference, and a conflict where a
 * side wrote it, never a name left naming a column the table does not have.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import type { Resolutions } from '../../src/engine/types';
import { tableBook, withColumnDeleted } from './builders/table-book';
import { newProblems } from './builders/valid';

const NAMES =
  '<definedNames><definedName name="Ex">Table1[Extra]</definedName><definedName name="ExSum">SUM(Table1[[#Data],[Extra]])</definedName></definedNames>';

async function withNames(book: Buffer): Promise<Buffer> {
  const zip = await JSZip.loadAsync(book);
  const xml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  zip.file('xl/workbook.xml', xml.replace('</sheets>', `</sheets>${NAMES}`));
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function merged(resolutions: Resolutions = {}) {
  const base = tableBook({ note: 'base', extraColumn: 'Extra' });
  const main = await withNames(base);
  const draft = await withColumnDeleted(base, 'C');
  const models = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(models[0], models[1], models[2], resolutions);
  const written = await result.write({ base, main, branch: draft });
  const workbook =
    (await (await JSZip.loadAsync(written.buffer)).file('xl/workbook.xml')?.async('string')) ?? '';
  return {
    result,
    names: [...workbook.matchAll(/<definedName name="([^"]*)"[^>]*>([^<]*)</g)].map((m) => [
      m[1],
      m[2],
    ]),
    problems: newProblems(written.buffer, [base, main], written.notices),
    notices: written.notices ?? [],
  };
}

describe('Main adds names over a table column the draft deletes', () => {
  it('a conflict for each, the names #REF! as merged, and no file Excel repairs', async () => {
    const { result, names, problems, notices } = await merged();
    expect(result.conflicts.map((conflict) => conflict.location).toSorted()).toEqual([
      'Ex',
      'ExSum',
    ]);
    expect(result.conflicts[0].description).toContain('Table1[Extra]');
    expect(result.conflicts[0].description).toContain('#REF!');
    expect(names).toEqual([
      ['Ex', '#REF!'],
      ['ExSum', 'SUM(#REF!)'],
    ]);
    expect(notices.join(' ')).toContain('show #REF!: Ex and ExSum');
    expect(problems).toEqual([]);
  });

  it('decided as removed: the name is not in the merged file', async () => {
    const first = await merged();
    const ex = first.result.conflicts.find((conflict) => conflict.location === 'Ex');
    const { names } = await merged({ [ex?.id ?? '']: 'remove' });
    expect(names.map(([name]) => name)).toEqual(['ExSum']);
  });
});

describe('Main adds a validation over a table column the draft deletes', () => {
  it('a conflict, and the rule’s formula #REF! as merged', async () => {
    const base = tableBook({ note: 'base', extraColumn: 'Extra' });
    const zip = await JSZip.loadAsync(base);
    const sheetPath = 'xl/worksheets/sheet1.xml';
    const xml = (await zip.file(sheetPath)?.async('string')) ?? '';
    zip.file(
      sheetPath,
      xml.replace(
        '</sheetData>',
        '</sheetData><dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="G2"><formula1>INDEX(Table1[Extra],1)</formula1></dataValidation></dataValidations>',
      ),
    );
    const main = await zip.generateAsync({ type: 'nodebuffer' });
    const draft = await withColumnDeleted(base, 'C');
    const models = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(models[0], models[1], models[2], {});
    expect(result.conflicts).toHaveLength(1);
    expect(result.conflicts[0].description).toContain('“Table1[Extra]”');
    expect(result.model.sheets[0].validations?.[0]?.xml).toContain(
      '<formula1>INDEX(#REF!,1)</formula1>',
    );
  });
});
