/**
 * A table's header cell names its column, and formulas use the name
 * (Table1[Amt]). Typing a different name there (or clearing it) would leave
 * the column and those formulas under the old name, which Excel repairs on
 * opening. Excel renames all three together; the engine does not, so it
 * refuses the edit with the reason. Before, the header was changed alone.
 */
import { describe, expect, it } from 'vitest';
import { InvalidEditError } from '../../src/engine/common/errors';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { tableBook } from './builders/table-book';

const file = tableBook();
const set = (addr: string, input: string) =>
  applyEditsDetailed(file, [{ kind: 'set', sheet: 'S1', addr, input }]);

describe('typing over a table’s header cell', () => {
  it.each([
    ['renamed', 'Amount'],
    ['cleared', ''],
    ['given the other column’s name', 'Name'],
    ['given a formula', '=1+1'],
  ])('is refused when the column would be %s', async (_label, input) => {
    const error = await set('B1', input).catch((e: unknown) => e);
    expect(error).toBeInstanceOf(InvalidEditError);
    expect((error as Error).message).toContain(
      'the header of the column “Amt” of the table Table1',
    );
  });

  it('is allowed when it keeps the name, and so is an edit inside the table', async () => {
    const same = await set('B1', 'Amt');
    expect((await parseXlsx(same.buffer)).sheets[0].cells['1:2']?.value).toBe('Amt');
    const data = await set('B2', '9');
    expect((await parseXlsx(data.buffer)).sheets[0].cells['2:2']?.value).toBe(9);
  });
});
