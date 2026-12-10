/**
 * Circular references (sixth review, must 1). A model with iterative
 * calculation on may mean one (interest on an average balance); the engine
 * gives #CYCLE!, which Excel does not have. Cells in a cycle, and what they
 * feed, keep Excel's values and are marked not recalculated, and no error
 * outside Excel's own set is ever written.
 */
import { describe, expect, it } from 'vitest';
import { validatePackage } from '../../src/engine/common/validate';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed, recalcXlsxDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

const ITERATE = '<calcPr calcId="191029" iterate="1" iterateCount="100" iterateDelta="0.000001"/>';

/** B1 = A1 + 0.1*C1, C1 = 0.5*B1, D1 = B1*2: Excel iterates to B1 = A1/0.95. */
function circular(stored: boolean): Buffer {
  const v = (value: number): string => (stored ? `<v>${value}</v>` : '');
  return buildZip(
    oneSheet(
      '<sheetData><row r="1"><c r="A1"><v>100</v></c>' +
        `<c r="B1"><f>A1+0.1*C1</f>${v(100 / 0.95)}</c>` +
        `<c r="C1"><f>0.5*B1</f>${v(100 / 1.9)}</c>` +
        `<c r="D1"><f>B1*2</f>${v(200 / 0.95)}</c>` +
        '<c r="E1"><f>A1*3</f><v>300</v></c></row></sheetData>',
      ITERATE,
    ),
  );
}

const values = async (buffer: Buffer): Promise<Record<string, unknown>> => {
  const cells = (await parseXlsx(buffer)).sheets[0].cells;
  return Object.fromEntries(
    ['1:2', '1:3', '1:4', '1:5'].map((key) => [key, cells[key]?.value ?? null]),
  );
};

describe('a circular reference', () => {
  it.each([
    ['with the values Excel stored', true],
    ['with no stored values', false],
  ])('%s: an edit marks the cycle and what it feeds, and writes no #CYCLE!', async (_, stored) => {
    const out = await applyEditsDetailed(circular(stored), [
      { kind: 'set', sheet: 'S1', addr: 'A1', input: '200' },
    ]);
    expect(out.notRecalculated).toEqual(["'S1'!B1", "'S1'!C1", "'S1'!D1"]);
    const after = await values(out.buffer);
    expect(JSON.stringify(after)).not.toContain('CYCLE');
    // a formula outside the cycle is recalculated
    expect(after['1:5']).toBe(600);
  });

  it('a whole recalculation writes no #CYCLE! either', async () => {
    const out = await recalcXlsxDetailed(circular(false));
    expect(JSON.stringify(await values(out.buffer))).not.toContain('CYCLE');
  });

  it('the validator finds an error value Excel does not have', () => {
    const messages = validatePackage(
      buildZip(
        oneSheet('<sheetData><row r="1"><c r="A1" t="e"><v>#CYCLE!</v></c></row></sheetData>'),
      ),
      { cells: true },
    ).map((problem) => problem.message);
    expect(messages.join('\n')).toMatch(/#CYCLE!/);
    // Excel's own errors pass
    expect(
      validatePackage(
        buildZip(
          oneSheet('<sheetData><row r="1"><c r="A1" t="e"><v>#N/A</v></c></row></sheetData>'),
        ),
        { cells: true },
      ),
    ).toEqual([]);
  });
});
