/**
 * The self-check names a reference past Excel's grid (the round-18 census,
 * F12): a defined name, a validation or a formula reaching row 1,048,577 or a
 * column past XFD. The census found a defined name the self-check passed,
 * since all three versions' copies agreed.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { must } from '../../src/engine/common/must';
import { referencesPastGrid } from '../../src/engine/xlsx/grid-check';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

describe('references past the grid', () => {
  it.each([
    ['A$1:A1048577', ['A1048577']],
    ['MAX(S!A$1:A1048576)+1', []],
    ['SUM($B$2:$B$1048577)', ['$B$1048577']],
    ['A1:XFE1', ['XFE1']],
    ['A1:XFD1', []],
    ['1:1048577', ['1:1048577']],
    ['1:1048576', []],
    // a string, a quoted sheet name, a function and a name are no references
    ['"A1048577"&LOG10(2)', []],
    ["'Q1048577'!A1", []],
    ['ZZZ1*2', []],
  ])('%s', (text, found) => {
    expect(referencesPastGrid(text)).toEqual(found);
  });
});

/** Sheet S1 with values in A1:A4, a defined name over the whole of column A and a validation over B. */
const book = () =>
  buildZip(
    oneSheet(
      `<sheetData>${[1, 2, 3, 4].map((r) => `<row r="${r}"><c r="A${r}"><v>${r}</v></c></row>`).join('')}</sheetData><dataValidations count="1"><dataValidation type="whole" sqref="B2:B1048576"><formula1>0</formula1></dataValidation></dataValidations>`,
      '<definedNames><definedName name="Everything">S1!$A$1:$A$1048576</definedName></definedNames>',
    ),
  );

describe('the self-check and the grid', () => {
  it('a row inserted on one side, one deleted on the other: nothing past the last row, and the check passes', async () => {
    const base = book();
    const main = (await applyEditsDetailed(base, [{ kind: 'insertRow', sheet: 'S1', row: 2 }]))
      .buffer;
    const draft = (await applyEditsDetailed(base, [{ kind: 'deleteRow', sheet: 'S1', row: 4 }]))
      .buffer;
    const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(b, m, d, {});
    const written = await result.write({ base, main, branch: draft });
    const zip = await JSZip.loadAsync(written.buffer);
    for (const name of ['xl/workbook.xml', 'xl/worksheets/sheet1.xml'])
      expect(await must(zip.file(name), name).async('string')).not.toContain('1048577');
    expect(result.selfCheck(await xlsxEngine.parse(written.buffer)).ok).toBe(true);
  });

  it.each([
    ['xl/workbook.xml', 'S1!$A$1:$A$1048576', 'S1!$A$1:$A$1048577', 'the defined name Everything'],
    [
      'xl/worksheets/sheet1.xml',
      'sqref="B3:B1048576"',
      'sqref="B3:B1048577"',
      'the data validation on “S1”',
    ],
  ])('a written file with %s past the last row is residue', async (part, was, is, place) => {
    const base = book();
    const main = (await applyEditsDetailed(base, [{ kind: 'insertRow', sheet: 'S1', row: 2 }]))
      .buffer;
    const [b, m] = await Promise.all([base, main].map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(b, m, b, {});
    const written = await result.write({ base, main, branch: base });
    const zip = await JSZip.loadAsync(written.buffer);
    const xml = await must(zip.file(part), part).async('string');
    expect(xml).toContain(was);
    zip.file(part, xml.replace(was, is));
    const broken = await zip.generateAsync({ type: 'nodebuffer' });
    const check = result.selfCheck(await xlsxEngine.parse(broken));
    expect(check.ok).toBe(false);
    expect(check.residue.join(' ')).toContain(place);
    expect(check.residue.join(' ')).toContain('past Excel’s last row');
  });
});
