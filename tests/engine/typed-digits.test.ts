/**
 * A typed number keeps the 15 significant digits Excel keeps, as Excel does
 * (it puts zeros in place of the rest), and the edit says so (review 7,
 * minor 10). Before, 1234567890123456789 became 1234567890123456800.
 */
import { describe, expect, it } from 'vitest';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { parseUserInput } from '../../src/engine/xlsx/values';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { itemWorkbook } from './builders/items';

describe('a typed number past 15 significant digits', () => {
  it.each([
    ['1234567890123456789', 1234567890123450000],
    ['-1234567890123456789', -1234567890123450000],
    ['0.1234567890123456789', 0.123456789012345],
    ['12,345,678,901,234,567', 12345678901234500],
    ['$1234567890.1234567', 1234567890.12345],
  ])('%s is %d', (typed, stored) => {
    const parsed = parseUserInput(typed);
    expect(parsed.value).toBe(stored);
    expect(parsed.cut).toBeDefined();
  });

  it.each(['123456789012345', '0.000123456789012345', '1E+20', '12.5'])(
    '%s is kept whole, with nothing to say',
    (typed) => {
      expect(parseUserInput(typed).cut).toBeUndefined();
    },
  );

  it('an edit writes Excel’s number and says what it kept', async () => {
    const out = await applyEditsDetailed(itemWorkbook({ sheets: [{ name: 'S', rows: [[1]] }] }), [
      { kind: 'set', sheet: 'S', addr: 'A1', input: '1234567890123456789' },
    ]);
    expect((await parseXlsx(out.buffer)).sheets[0].cells['1:1']?.value).toBe(1234567890123450000);
    expect(out.notices.join(' ')).toMatch(/S!A1.*15 significant digits.*1234567890123450000/);
  });
});
