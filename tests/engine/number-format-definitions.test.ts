/**
 * A cell format's number format is defined by the styles' <numFmts> list
 * alone (round 11, sweep): a conditional format's differential format (a
 * <dxf>) carries a <numFmt> of its own, often with the same number, and it
 * was read as the definition. So simple-monthly-budget.xlsx with number
 * format 164 removed from <numFmts> compared as no change, though its money
 * cells then show bare numbers, and the validator took 164 as defined.
 */
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { validatePackage } from '../../src/engine/common/validate';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';

const FILE = 'tests/fixtures/real/xlsx/simple-monthly-budget.xlsx';
const DEFINITION = '<numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0.00"/>';

/** The file with number format 164's definition taken out of <numFmts> (its rules' dxfs keep theirs). */
async function withoutDefinition(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(readFileSync(FILE));
  const styles = (await zip.file('xl/styles.xml')?.async('string')) ?? '';
  const list = /<numFmts\b[^>]*>[\s\S]*?<\/numFmts>/.exec(styles)?.[0] ?? '';
  expect(list).toContain(DEFINITION);
  // the rules' differential formats carry the same number: what was read in its place
  expect(styles.replace(list, '')).toContain(DEFINITION);
  zip.file(
    'xl/styles.xml',
    styles.replace(list, () => list.replace(DEFINITION, '')),
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('a number format defined only in a rule’s differential format', () => {
  it('is not a cell format’s definition: removing the definition is a change', async () => {
    const before = await parseXlsx(readFileSync(FILE));
    const after = await parseXlsx(await withoutDefinition());
    expect(xlsxEngine.diff(before, after).summary).not.toBe('No changes');
  });

  it('is not a definition to the validator either', async () => {
    const messages = validatePackage(await withoutDefinition(), { cells: true }).map(
      (problem) => problem.message,
    );
    expect(messages.some((message) => message.includes('the number format 164'))).toBe(true);
  });
});
