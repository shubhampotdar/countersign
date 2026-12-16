/**
 * Names merged three ways that collide (the fifteenth review, should 4, probe
 * t06): Main renames a column Amount and the draft another column of the same
 * table Amount (or amount: Excel compares without case), or the draft renames
 * the table to a defined name Main added. Each change was taken from its side,
 * so the merged file named two things alike and Excel would repair it on
 * opening. Each is a conflict naming both now; the side that gives way has its
 * change undone, in the table's part, its header and its own formulas.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { MergeConflict, Resolutions } from '../../src/engine/types';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { tableBook } from './builders/table-book';

type Files = Record<string, string>;

async function edited(bytes: Buffer, change: (files: Files) => void): Promise<Buffer> {
  const zip = await JSZip.loadAsync(bytes);
  const files: Files = {};
  for (const name of Object.keys(zip.files))
    if (!zip.files[name].dir) files[name] = (await zip.file(name)?.async('string')) ?? '';
  const before = { ...files };
  change(files);
  for (const [name, text] of Object.entries(files)) if (before[name] !== text) zip.file(name, text);
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** A column renamed as Excel renames it: the table part, the header cell and the formulas. */
const columnRenamed = (from: string, to: string, header: string) => (files: Files) => {
  files['xl/tables/table1.xml'] = files['xl/tables/table1.xml'].replace(
    `name="${from}"`,
    `name="${to}"`,
  );
  files['xl/worksheets/sheet1.xml'] = files['xl/worksheets/sheet1.xml']
    .replace(new RegExp(`(<c r="${header}"[^>]*><is><t>)${from}(</t>)`), `$1${to}$2`)
    .replaceAll(`[${from}]`, `[${to}]`);
};

/** The table renamed: its part and every formula naming it. */
const tableRenamed = (to: string) => (files: Files) => {
  files['xl/tables/table1.xml'] = files['xl/tables/table1.xml'].replace(
    /name="Table1" displayName="Table1"/,
    `name="${to}" displayName="${to}"`,
  );
  files['xl/worksheets/sheet1.xml'] = files['xl/worksheets/sheet1.xml'].replaceAll(
    'Table1[',
    `${to}[`,
  );
};

/** A defined name added. */
const nameAdded = (name: string) => (files: Files) => {
  files['xl/workbook.xml'] = files['xl/workbook.xml'].replace(
    '</sheets>',
    `</sheets><definedNames><definedName name="${name}">Sheet1!$E$1</definedName></definedNames>`,
  );
};

interface Merged {
  conflicts: MergeConflict[];
  table: string;
  sheet: string;
  book: string;
  check: boolean;
}

async function merge(
  base: Buffer,
  main: Buffer,
  draft: Buffer,
  resolutions: Resolutions = {},
): Promise<Merged> {
  const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, resolutions);
  const written = await result.write({ base, main, branch: draft });
  const zip = await JSZip.loadAsync(written.buffer);
  const text = async (name: string) => (await zip.file(name)?.async('string')) ?? '';
  return {
    conflicts: result.conflicts,
    table: await text('xl/tables/table1.xml'),
    sheet: await text('xl/worksheets/sheet1.xml'),
    book: await text('xl/workbook.xml'),
    check: result.selfCheck(await xlsxEngine.parse(written.buffer)).ok,
  };
}

const columnsOf = (table: string) =>
  [...table.matchAll(/<tableColumn [^>]*name="([^"]*)"/g)].map((match) => match[1]);
const tableNameOf = (table: string) => /<table [^>]*?\bname="([^"]*)"/.exec(table)?.[1];
const resolved = (conflict: MergeConflict | undefined, choice: string): Resolutions =>
  conflict ? { [conflict.id]: choice } : {};

const mainOf = (to: string) =>
  edited(tableBook({ note: 'main', extraColumn: 'Qty' }), columnRenamed('Qty', to, 'C1'));

describe('names merged three ways that collide', () => {
  const base = tableBook({ note: 'base', extraColumn: 'Qty' });

  for (const [mainName, draftName] of [
    ['Amount', 'Amount'],
    ['amount', 'AMOUNT'],
  ])
    it(`two columns of one table renamed ${mainName} and ${draftName}: a conflict naming both`, async () => {
      const main = await mainOf(mainName);
      const draft = await edited(base, columnRenamed('Amt', draftName, 'B1'));
      const asked = await merge(base, main, draft);
      expect(asked.conflicts).toHaveLength(1);
      const [conflict] = asked.conflicts;
      expect(conflict.kind).toBe('item');
      expect(conflict.description).toContain('“Qty”');
      expect(conflict.description).toContain('“Amt”');
      expect(conflict.options.map((option) => option.key)).toEqual(['main', 'branch']);

      // Main's stands: the draft's rename undone
      const mains = await merge(base, main, draft, resolved(conflict, 'main'));
      expect(columnsOf(mains.table)).toEqual(['Name', 'Amt', mainName]);
      expect(mains.sheet).toContain('Table1[Amt]');
      expect(mains.check).toBe(true);

      // the draft's stands: Main's rename undone
      const drafts = await merge(base, main, draft, resolved(conflict, 'branch'));
      expect(columnsOf(drafts.table)).toEqual(['Name', draftName, 'Qty']);
      expect(drafts.sheet).toContain(`Table1[${draftName}]`);
      expect(drafts.check).toBe(true);
    });

  it('the table renamed to a defined name the other side added: a conflict naming both', async () => {
    const main = await edited(tableBook({ note: 'main' }), nameAdded('AmtSum'));
    const draft = await edited(tableBook({ note: 'base' }), tableRenamed('amtsum'));
    const tableBase = tableBook({ note: 'base' });
    const asked = await merge(tableBase, main, draft);
    expect(asked.conflicts).toHaveLength(1);
    const [conflict] = asked.conflicts;
    expect(conflict.description).toContain('defined name');
    expect(conflict.description).toContain('“Table1”');

    const mains = await merge(tableBase, main, draft, resolved(conflict, 'main'));
    expect(tableNameOf(mains.table)).toBe('Table1');
    expect(mains.book).toContain('name="AmtSum"');
    expect(mains.sheet).toContain('Table1[Amt]');
    expect(mains.check).toBe(true);

    const drafts = await merge(tableBase, main, draft, resolved(conflict, 'branch'));
    expect(tableNameOf(drafts.table)).toBe('amtsum');
    expect(drafts.book).not.toContain('name="AmtSum"');
    expect(drafts.check).toBe(true);
  });

  it('renames that do not collide are merged without a question', async () => {
    const main = await mainOf('Count');
    const draft = await edited(base, columnRenamed('Amt', 'Amount', 'B1'));
    const merged = await merge(base, main, draft);
    expect(merged.conflicts).toEqual([]);
    expect(columnsOf(merged.table)).toEqual(['Name', 'Amount', 'Count']);
  });
});
