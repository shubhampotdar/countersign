/**
 * A table's column renamed by the merge reaches the draft's defined names,
 * validations and conditional formats as it reaches the draft's cells (the
 * thirteenth review, D): Main renaming a column, and the draft's added
 * column named as Excel names a second one (Note2) because Main added a
 * "Note" too. Until then only cells were rewritten (merge.ts handed the
 * item merge the deletions alone), and the items kept naming the old column.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { tableBook, withColumnInserted } from './builders/table-book';

async function edited(
  bytes: Buffer,
  change: (files: Record<string, string>) => void,
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(bytes);
  const files: Record<string, string> = {};
  for (const name of Object.keys(zip.files))
    if (!zip.files[name].dir) files[name] = (await zip.file(name)?.async('string')) ?? '';
  const before = { ...files };
  change(files);
  for (const [name, text] of Object.entries(files)) if (before[name] !== text) zip.file(name, text);
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** The draft's name, validation, rule and cell, each reading the table's column `column`. */
const reading = (column: string) => (files: Record<string, string>) => {
  files['xl/workbook.xml'] = files['xl/workbook.xml'].replace(
    '</sheets>',
    `</sheets><definedNames><definedName name="ColSum">SUM(Table1[${column}])</definedName></definedNames>`,
  );
  files['xl/worksheets/sheet1.xml'] = files['xl/worksheets/sheet1.xml'].replace(
    '</sheetData>',
    `<row r="8"><c r="A8"><f>SUM(Table1[${column}])</f><v>0</v></c></row></sheetData>` +
      `<conditionalFormatting sqref="G2:G4"><cfRule type="expression" priority="1"><formula>G2=INDEX(Table1[${column}],1)</formula></cfRule></conditionalFormatting>` +
      `<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="G2"><formula1>INDEX(Table1[${column}],1)</formula1></dataValidation></dataValidations>`,
  );
};

async function merged(base: Buffer, main: Buffer, draft: Buffer) {
  const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, {});
  expect(result.conflicts.map((c) => c.description)).toEqual([]);
  const written = await result.write({ base, main, branch: draft });
  const zip = await JSZip.loadAsync(written.buffer);
  const read = async (name: string) => (await zip.file(name)?.async('string')) ?? '';
  const sheet = await read('xl/worksheets/sheet1.xml');
  return {
    name: /<definedName name="ColSum">([^<]*)<\/definedName>/.exec(
      await read('xl/workbook.xml'),
    )?.[1],
    cell: /<c r="A8"[^>]*><f>([^<]*)<\/f>/.exec(sheet)?.[1],
    rule: /<cfRule[^>]*><formula>([^<]*)<\/formula>/.exec(sheet)?.[1],
    validation: /<formula1>([^<]*)<\/formula1>/.exec(sheet)?.[1],
    check: result.selfCheck(await xlsxEngine.parse(written.buffer)),
  };
}

describe('a table column renamed by the merge, read by the draft’s items', () => {
  it('Main renames Amt to Amount: the draft’s name, rule and validation read Amount, as its cell does', async () => {
    const base = tableBook();
    const out = await merged(
      base,
      tableBook({ amountName: 'Amount' }),
      await edited(base, reading('Amt')),
    );
    expect(out).toMatchObject({
      cell: 'SUM(Table1[Amount])',
      name: 'SUM(Table1[Amount])',
      rule: 'G2=INDEX(Table1[Amount],1)',
      validation: 'INDEX(Table1[Amount],1)',
    });
    expect(out.check.ok).toBe(true);
  });

  it('both add a column Note: the draft’s, named Note2, is what its items read', async () => {
    const base = tableBook();
    const main = await withColumnInserted(base, 'B', { id: 3 });
    const draft = await edited(await withColumnInserted(base, 'C', { id: 3 }), reading('Note'));
    const out = await merged(base, main, draft);
    expect(out.cell).toBe('SUM(Table1[Note2])');
    expect(out).toMatchObject({
      name: 'SUM(Table1[Note2])',
      rule: 'H2=INDEX(Table1[Note2],1)',
      validation: 'INDEX(Table1[Note2],1)',
    });
  });
});
