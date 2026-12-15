/**
 * Guard H, option (b): a change the patch writer cannot make goes to the
 * rebuild writer. Where its file would be one Excel repairs, the merge is
 * refused, and the refusal says which change Countersign cannot merge yet and
 * what to do instead (common/written-faults.ts, cannotMergeYet).
 *
 * Columns are on the patch writer since round 11: a column inserted beside a
 * table moves it whole, and one inserted inside it gives it the inserting
 * side's table column (table-columns.test.ts), patched. Both sides adding a
 * column of the same name to a table is not: a table cannot have two, the
 * rebuild drops the table (it names that in `lost`), so the formula would
 * name a table the file does not have, and Excel would drop it.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { cannotMergeYet } from '../../src/engine/common/written-faults';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { tableBook, withColumnInserted } from './builders/table-book';

describe('a column inserted on a sheet with an Excel table a formula uses', () => {
  it('beside the table: patched, the table moved whole, the formula still naming it', async () => {
    const base = tableBook({ note: 'base' });
    const main = tableBook({ note: 'main' });
    const draft = await withColumnInserted(base, 'A');
    const result = xlsxEngine.merge(
      await parseXlsx(base),
      await parseXlsx(main),
      await parseXlsx(draft),
      {},
    );
    const written = await result.write({ base, main, branch: draft });
    expect(written.writer).toBe('patch');
    expect(written.lost ?? []).toEqual([]);
    const zip = await JSZip.loadAsync(written.buffer);
    expect(await zip.file('xl/tables/table1.xml')?.async('string')).toContain('ref="B1:C5"');
    expect(result.selfCheck(await parseXlsx(written.buffer)).ok).toBe(true);
  });

  it('inside the table: patched, the table gaining the draft’s column', async () => {
    const base = tableBook({ note: 'base' });
    const main = tableBook({ note: 'main' });
    const draft = await withColumnInserted(base, 'B');
    const result = xlsxEngine.merge(
      await parseXlsx(base),
      await parseXlsx(main),
      await parseXlsx(draft),
      {},
    );
    const written = await result.write({ base, main, branch: draft });
    expect(written.writer).toBe('patch');
    expect(written.lost ?? []).toEqual([]);
    expect(result.selfCheck(await parseXlsx(written.buffer)).ok).toBe(true);
  });

  it('a column of the same name added by both sides: refused, with the problems in the residue and the way through in its own field', async () => {
    const base = tableBook({ note: 'base' });
    const main = await withColumnInserted(tableBook({ note: 'main' }), 'B', { id: 3 });
    const draft = await withColumnInserted(base, 'C', {
      id: 3,
      formula: 'Table1[[#This Row],[Amt]]*2',
    });
    const result = xlsxEngine.merge(
      await parseXlsx(base),
      await parseXlsx(main),
      await parseXlsx(draft),
      {},
    );
    expect(result.unresolved).toEqual([]);
    const written = await result.write({ base, main, branch: draft });
    expect(written.writer).toBe('rebuild');
    expect(written.lost).toContain('1 Excel table');
    const check = result.selfCheck(await parseXlsx(written.buffer));
    expect(check.ok).toBe(false);
    // the way through is a field of its own; the residue holds only the problems
    expect(check.wayThrough).toBe(
      cannotMergeYet('adding a second column named “Note” to the table “Table1” on “S1”'),
    );
    expect(check.wayThrough).toBe(
      'Adding a second column named “Note” to the table “Table1” on “S1” cannot be merged by Countersign yet. Make the change in Excel on top of Main as it is now, and propose that file instead.',
    );
    expect(check.residue.join('\n')).toContain('Table1[Amt] names no table');
    expect(
      check.residue.every((line) =>
        line.startsWith('Excel would repair the merged file on opening: '),
      ),
    ).toBe(true);
  });
});
