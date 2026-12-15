/**
 * What the packages hold beyond the models, merged with nothing lost unsaid.
 * Once the comparison could see the parts beyond the cells (the tenth
 * review), the workbook sweep found merges that lost a change there with
 * nothing said: the draft's default cell format, formats beyond what the
 * cell list shows, a cell or a row cleared with its format.
 *
 * The eleventh review's rule: nothing a side changed is missing from the
 * merged file unless it is carried, decided or named, and what was not
 * carried is computed (the self-check's `notCarried`), not only reported by
 * the writer. A cell's format is merged three ways like its value
 * (cell-format.ts), in both writers; so are the default format and the
 * rows' and columns' styles (unmodelled.ts). These were the sweep's cases.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { mutations, workbookEdits } from './builders/sweep';

const REAL = join(__dirname, '../fixtures/real/xlsx');

/** The draft is the mutation, Main the file as it was: what the merge writes, says and checks. */
async function merged(file: string, key: string) {
  const base = readFileSync(join(REAL, file));
  const mutation = (await mutations(base)).find((one) => one.key === key);
  if (!mutation) throw new Error(`no mutation ${key} of ${file}`);
  const [b, d] = await Promise.all([xlsxEngine.parse(base), xlsxEngine.parse(mutation.bytes)]);
  const result = xlsxEngine.merge(b, b, d, {});
  const written = await result.write({ base, main: base, branch: mutation.bytes });
  const read = await xlsxEngine.parse(written.buffer);
  const check = result.selfCheck(read);
  return {
    // what of the draft the merged file does not hold
    missing: workbookEdits(diffWorkbooks(d, read)),
    named: [...(written.lost ?? []), ...(check.notCarried ?? [])],
    ok: check.ok,
  };
}

describe('a change beyond the cells is carried, named, or stops the merge', () => {
  it.each([
    [
      'right-to-left.xlsx',
      'xl/worksheets/sheetN.xml row (removed)',
      'a row cleared with its format',
    ],
    ['comments.xlsx', 'xl/styles.xml font (removed)', 'the default font removed'],
    ['comments.xlsx', 'xl/styles.xml sz val', 'the default font’s size'],
    ['xlookup.xlsx', 'xl/worksheets/sheetN.xml c s', 'the style of a cell'],
    [
      'simple-monthly-budget.xlsx',
      'xl/worksheets/sheetN.xml c (removed)',
      'a cell cleared with its format',
    ],
    [
      'simple-monthly-budget.xlsx',
      'xl/worksheets/sheetN.xml row (removed)',
      'a row with its format',
    ],
  ])('%s, %s (%s): carried, nothing named', async (file, key) => {
    const { missing, named, ok } = await merged(file, key);
    expect(missing).toEqual([]);
    expect(named).toEqual([]);
    expect(ok).toBe(true);
  });

  it('a draft’s style the merged file cannot hold (a number format it does not define) is named by place', async () => {
    const { missing, named, ok } = await merged(
      'DateFormatTests.xlsx',
      'xl/styles.xml numFmt numFmtId',
    );
    expect(missing.length).toBeGreaterThan(0);
    expect(ok).toBe(true);
    expect(named).toContainEqual(
      expect.stringMatching(/^The draft’s .*Tests!C2 .* was not carried\.$/),
    );
  });
});
