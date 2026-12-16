/**
 * A table's names merged field by field, three ways (the fourteenth review,
 * should 1, probe t05 R7 and R9): the table renamed on one side and one of
 * its columns on the other. Until then the table part was taken whole,
 * Main's kept, so the merged file kept the old table name while the draft's
 * formulas named the new one, and Excel would repair the file on opening.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { tableBook } from './builders/table-book';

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

/** The table renamed, as Excel renames it: its part and every formula naming it. */
const renamedTo = (to: string) => (files: Record<string, string>) => {
  files['xl/tables/table1.xml'] = files['xl/tables/table1.xml'].replace(
    /name="Table1" displayName="Table1"/,
    `name="${to}" displayName="${to}"`,
  );
  files['xl/worksheets/sheet1.xml'] = files['xl/worksheets/sheet1.xml'].replaceAll(
    'Table1[',
    `${to}[`,
  );
};

/** A defined name summing the table's amount column. */
const summing = (formula: string) => (files: Record<string, string>) => {
  files['xl/workbook.xml'] = files['xl/workbook.xml'].replace(
    '</sheets>',
    `</sheets><definedNames><definedName name="AmtSum">${formula}</definedName></definedNames>`,
  );
};

const both =
  (...changes: Array<(files: Record<string, string>) => void>) =>
  (files: Record<string, string>) => {
    for (const change of changes) change(files);
  };

async function merged(base: Buffer, main: Buffer, draft: Buffer) {
  const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, {});
  expect(result.conflicts.map((c) => c.description)).toEqual([]);
  const written = await result.write({ base, main, branch: draft });
  const zip = await JSZip.loadAsync(written.buffer);
  const table = (await zip.file('xl/tables/table1.xml')?.async('string')) ?? '';
  const book = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  return {
    table: /<table\b[^>]*\bname="([^"]*)"[^>]*\bdisplayName="([^"]*)"/.exec(table)?.slice(1),
    columns: [...table.matchAll(/<tableColumn\b[^>]*\bname="([^"]*)"/g)].map((found) => found[1]),
    name: /<definedName name="AmtSum">([^<]*)</.exec(book)?.[1],
    lost: written.lost ?? [],
    check: result.selfCheck(await xlsxEngine.parse(written.buffer)),
  };
}

describe('a table renamed on one side, one of its columns on the other', () => {
  it('R7 Main renames Amt to Amount; the draft renames the table to Sales: both names arrive', async () => {
    const out = await merged(
      tableBook({ note: 'base' }),
      tableBook({ note: 'main', amountName: 'Amount' }),
      await edited(
        tableBook({ note: 'base' }),
        both(renamedTo('Sales'), summing('SUM(Sales[Amt])')),
      ),
    );
    expect(out.table).toEqual(['Sales', 'Sales']);
    expect(out.columns).toEqual(['Name', 'Amount']);
    expect(out.name).toBe('SUM(Sales[Amount])');
    expect(out.lost).toEqual([]);
    expect(out.check.ok).toBe(true);
    expect(out.check.notCarried ?? []).toEqual([]);
  });

  it('R9 the draft renames Amt to Amount; Main renames the table to Sales: both names arrive', async () => {
    const out = await merged(
      tableBook({ note: 'base' }),
      await edited(
        tableBook({ note: 'main' }),
        both(renamedTo('Sales'), summing('SUM(Sales[Amt])')),
      ),
      tableBook({ note: 'base', amountName: 'Amount' }),
    );
    expect(out.table).toEqual(['Sales', 'Sales']);
    expect(out.columns).toEqual(['Name', 'Amount']);
    expect(out.name).toBe('SUM(Sales[Amount])');
    expect(out.lost).toEqual([]);
    expect(out.check.ok).toBe(true);
    expect(out.check.notCarried ?? []).toEqual([]);
  });

  it('both rename the table differently: Main’s part is kept and the merge names it', async () => {
    const [base, main, draft] = [
      tableBook({ note: 'base' }),
      await edited(tableBook({ note: 'main', amountName: 'Amount' }), renamedTo('Sales')),
      await edited(tableBook({ note: 'base' }), renamedTo('Orders')),
    ];
    const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(b, m, d, {});
    if (result.conflicts.length) return;
    const written = await result.write({ base, main, branch: draft });
    const table =
      (await (
        await JSZip.loadAsync(written.buffer)
      )
        .file('xl/tables/table1.xml')
        ?.async('string')) ?? '';
    expect(table).not.toContain('name="Orders"');
    expect((written.lost ?? []).join(' ')).toMatch(/Excel table/);
  });
});
