/**
 * Guard H, option (b): column inserts and deletes and sheet renames stay on
 * the rebuild writer for 1.0. Where its file would be one Excel repairs, the
 * merge is refused, and the refusal says which change Countersign cannot
 * merge yet and what to do instead (common/written-faults.ts, cannotMergeYet).
 *
 * The case: the draft inserts a column on a sheet with an Excel table that a
 * formula uses. The rebuild drops the table (it names that in `lost`), so the
 * formula would name a table the file does not have, and Excel would drop it.
 */
import { describe, expect, it } from 'vitest';
import { cannotMergeYet } from '../../src/engine/common/written-faults';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { tableBook, withColumnInserted } from './builders/table-book';

describe('a column inserted on a sheet with an Excel table a formula uses', () => {
  it('is refused, with the problems in the residue and the way through in its own field', async () => {
    const base = tableBook({ note: 'base' });
    const main = tableBook({ note: 'main' });
    const draft = await withColumnInserted(base);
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
    expect(check.wayThrough).toBe(cannotMergeYet('inserting or deleting columns on “S1”'));
    expect(check.wayThrough).toBe(
      'Inserting or deleting columns on “S1” cannot be merged by Countersign yet. Make the change in Excel on top of Main as it is now, and propose that file instead.',
    );
    expect(check.residue.join('\n')).toContain('Table1[Amt] names no table');
    expect(
      check.residue.every((line) =>
        line.startsWith('Excel would repair the merged file on opening: '),
      ),
    ).toBe(true);
  });
});
