/**
 * What the packages hold beyond the models, merged with nothing lost unsaid
 * (the tenth review). Once the comparison could see the parts beyond the
 * cells (must 4), the workbook sweep found 76 merges that lost a change
 * there with nothing said: the draft's default cell format, formats beyond
 * what the cell list shows, a cell cleared with its format.
 *
 * Done: the patch writer counts the cells that kept Main's formatting as
 * lost, as its notice says. Not done (reported, a decision is needed): the
 * rest. A self-check rule that stops a merge where the merged file is not a
 * side's and the other side did not change the place caught every case, but
 * stopped 47 merges of the suite whose loss the rebuild writer already
 * warns of in general words; the writer would first have to name each place
 * it cannot carry in `lost`.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { mutations, workbookEdits } from './builders/sweep';

const REAL = join(__dirname, '../fixtures/real/xlsx');

/** The draft is the mutation, Main the file as it was: what the merge writes, and what it says. */
async function merged(file: string, key: string) {
  const base = readFileSync(join(REAL, file));
  const mutation = (await mutations(base)).find((one) => one.key === key);
  if (!mutation) throw new Error(`no mutation ${key} of ${file}`);
  const [b, d] = await Promise.all([xlsxEngine.parse(base), xlsxEngine.parse(mutation.bytes)]);
  const result = xlsxEngine.merge(b, b, d, {});
  const written = await result.write({ base, main: base, branch: mutation.bytes });
  const read = await xlsxEngine.parse(written.buffer);
  return {
    // what of the draft the merged file does not hold
    missing: workbookEdits(diffWorkbooks(d, read)),
    lost: written.lost ?? [],
  };
}

describe('a change beyond the cells is carried, named, or stops the merge', () => {
  it('cells that kept Main’s formatting are lost, as the notice says', async () => {
    const { missing, lost } = await merged(
      'right-to-left.xlsx',
      'xl/worksheets/sheetN.xml row (removed)',
    );
    expect(missing.length).toBeGreaterThan(0);
    expect(lost).toEqual([expect.stringMatching(/kept Main’s formatting/)]);
  });

  // the sweep's silent cases, until the writer names each place it cannot carry
  it.todo('comments.xlsx, the draft’s default font removed: carried or named');
  it.todo('xlookup.xlsx, the draft’s style of a cell: carried or named');
  it.todo('simple-monthly-budget.xlsx, a cell cleared with its format: carried or named');
});
