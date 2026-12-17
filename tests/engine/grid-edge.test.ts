/**
 * Ranges that reach the edge of Excel's grid stay inside it (the nineteenth
 * review, must 2). Excel holds a range that runs to the last row (1,048,576)
 * or the last column (XFD) there: a row inserted inside it does not push it
 * to a row that does not exist, and a row deleted inside it does not pull it
 * short, since the sheet always has that many rows. A range ending one row
 * short moves as any other. Every place a range lives is held to it: a
 * formula, a defined name, a print area, a rule's range, a validation's; on
 * an edit and in a merge, where an untouched whole-column validation must
 * not read as changed by both sides.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { must } from '../../src/engine/common/must';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { AxisMap, transformFormula } from '../../src/engine/xlsx/formula';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

const text = (at: string, value: string) =>
  `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`;

/** Sheet S1: a header, three amounts, totals over ranges to the last row and one short of it, and the ranges stored elsewhere. */
function book(): Buffer {
  const rows = [
    `<row r="1">${text('A1', 'Name')}${text('B1', 'Amount')}</row>`,
    `<row r="2">${text('A2', 'a')}<c r="B2"><v>1</v></c></row>`,
    `<row r="3">${text('A3', 'b')}<c r="B3"><v>2</v></c></row>`,
    `<row r="4">${text('A4', 'c')}<c r="B4"><v>3</v></c></row>`,
    `<row r="6">${text('A6', 'Total')}<c r="B6"><f>SUM(B2:B1048576)</f><v>6</v></c><c r="C6"><f>SUM(B2:B1048575)</f><v>6</v></c><c r="D6"><f>COUNTA(A2:A1048576)</f><v>4</v></c><c r="E6"><f>SUM(F1:XFD1)</f><v>0</v></c></row>`,
  ].join('');
  const tail =
    '<conditionalFormatting sqref="B2:B1048576"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>1</formula></cfRule></conditionalFormatting>' +
    '<dataValidations count="1"><dataValidation type="whole" allowBlank="1" sqref="B2:B1048576"><formula1>0</formula1></dataValidation></dataValidations>';
  const names =
    '<definedNames><definedName name="Amounts">S1!$B$2:$B$1048576</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">S1!$A$1:$B$1048576</definedName></definedNames>';
  return buildZip(oneSheet(`<sheetData>${rows}</sheetData>${tail}`, names));
}

const partOf = async (buffer: Buffer, name: string) =>
  must((await JSZip.loadAsync(buffer)).file(name), name).async('string');

/** Each range of the written file, where it lives. */
async function ranges(buffer: Buffer) {
  const sheet = await partOf(buffer, 'xl/worksheets/sheet1.xml');
  const workbook = await partOf(buffer, 'xl/workbook.xml');
  const formulas = [...sheet.matchAll(/<f>([^<]*)<\/f>/g)].map((m) => m[1]);
  return {
    formulas,
    rule: /<conditionalFormatting sqref="([^"]*)"/.exec(sheet)?.[1],
    validation: /<dataValidation [^>]*sqref="([^"]*)"/.exec(sheet)?.[1],
    names: [...workbook.matchAll(/<definedName [^>]*>([^<]*)<\/definedName>/g)].map((m) => m[1]),
  };
}

describe('a range to the edge of the grid (the nineteenth review, must 2)', () => {
  it('stays at the last row when a row is inserted inside it; a range one short reaches it', async () => {
    const out = await applyEditsDetailed(book(), [{ kind: 'insertRow', sheet: 'S1', row: 3 }]);
    expect(await ranges(out.buffer)).toEqual({
      formulas: ['SUM(B2:B1048576)', 'SUM(B2:B1048576)', 'COUNTA(A2:A1048576)', 'SUM(F1:XFD1)'],
      rule: 'B2:B1048576',
      validation: 'B2:B1048576',
      names: ['S1!$B$2:$B$1048576', 'S1!$A$1:$B$1048576'],
    });
  });

  it('stays at the last row when a row is deleted inside it; a range one short moves up', async () => {
    const out = await applyEditsDetailed(book(), [{ kind: 'deleteRow', sheet: 'S1', row: 3 }]);
    expect(await ranges(out.buffer)).toEqual({
      formulas: ['SUM(B2:B1048576)', 'SUM(B2:B1048574)', 'COUNTA(A2:A1048576)', 'SUM(F1:XFD1)'],
      rule: 'B2:B1048576',
      validation: 'B2:B1048576',
      names: ['S1!$B$2:$B$1048576', 'S1!$A$1:$B$1048576'],
    });
  });

  it('stays at the last column when a column is inserted inside it', () => {
    // a column inserted at C: columns from C on move one right
    const cols = new AxisMap([0, 1, 2, 4, 5, 6, 7], 1);
    const move = (formula: string) =>
      transformFormula(formula, 'S1', () => ({ newName: 'S1', rows: AxisMap.identity(), cols }));
    expect(move('SUM(F1:XFD1)')).toBe('SUM(G1:XFD1)');
    expect(move('SUM(F1:XFC1)')).toBe('SUM(G1:XFD1)');
    expect(move('SUM(XFD1)')).toBe('SUM(#REF!)');
  });

  it('merges a row inserted on one side and deleted on the other with no question, every range at the last row', async () => {
    const base = book();
    const main = (await applyEditsDetailed(base, [{ kind: 'insertRow', sheet: 'S1', row: 3 }]))
      .buffer;
    const draft = (await applyEditsDetailed(base, [{ kind: 'deleteRow', sheet: 'S1', row: 4 }]))
      .buffer;
    const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(b, m, d, {});
    expect(result.conflicts).toEqual([]);
    const written = await result.write({ base, main, branch: draft });
    expect(written.lost).toBeUndefined();
    const check = result.selfCheck(await xlsxEngine.parse(written.buffer));
    expect(check.residue).toEqual([]);
    const got = await ranges(written.buffer);
    expect(got.rule).toBe('B2:B1048576');
    expect(got.validation).toBe('B2:B1048576');
    expect(got.names).toEqual(['S1!$B$2:$B$1048576', 'S1!$A$1:$B$1048576']);
    expect(got.formulas[0]).toBe('SUM(B2:B1048576)');
    expect(got.formulas[2]).toBe('COUNTA(A2:A1048576)');
    // one short of the edge, then a row in and a row out: Excel's answer depends on the order
    // (the insert first holds it at the edge), and either is inside the grid
    expect(['SUM(B2:B1048575)', 'SUM(B2:B1048576)']).toContain(got.formulas[1]);
  });
});
