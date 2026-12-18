/**
 * A name over one empty cell is that empty cell, as Excel reads it:
 * Field="" and ISBLANK(Field) are TRUE, LEN(Field) is 0, Field&"!" is "!",
 * and only a formula ending at the name alone (=Field) shows 0.
 * HyperFormula computes a name as a formula of its own and made its empty
 * value 0 there, so every formula reading the name read 0 (CERS3's
 * Validator, =AND(INDEX(IHZ_DET_HAZONBOARD,1,1)="",…), FALSE where Excel
 * stored TRUE). Calibration passed such a formula whenever the field held
 * something in the file, so clearing the field wrote the wrong value
 * unmarked (excel-rounding.ts lastOperationRounding).
 */
import { describe, expect, it } from 'vitest';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

const FORMULAS: Array<[col: string, formula: string, stored: string]> = [
  ['B', 'Field=""', '<v>0</v>'],
  ['C', 'ISBLANK(Field)', '<v>0</v>'],
  ['D', 'LEN(Field)', '<v>1</v>'],
  ['E', 'Field&amp;"!"', '<v>x!</v>'],
  ['F', 'INDEX(Field,1,1)=""', '<v>0</v>'],
  ['G', 'AND(INDEX(Field,1,1)="",INDEX(Other,1,1)="")', '<v>0</v>'],
  ['H', 'Field', '<v>x</v>'],
  // a name over one cell written as a range, as CERS3's: 'Incoming Hazmat'!$J$7:$J$7
  ['I', 'INDEX(Span,1,1)=""', '<v>0</v>'],
  ['J', 'LEN(Span)', '<v>1</v>'],
];
const TYPE: Record<string, string> = { B: 'b', C: 'b', E: 'str', F: 'b', G: 'b', H: 'str', I: 'b' };

/** A1 holds x, the names Field and Span are A1 (Span as A1:A1); Other is the empty Z1; B1:J1 read them. */
function book(): Buffer {
  const cells = FORMULAS.map(
    ([col, formula, stored]) =>
      `<c r="${col}1"${TYPE[col] ? ` t="${TYPE[col]}"` : ''}><f>${formula}</f>${stored}</c>`,
  ).join('');
  return buildZip(
    oneSheet(
      `<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>x</t></is></c>${cells}</row></sheetData>`,
      '<definedNames><definedName name="Field">S1!$A$1</definedName><definedName name="Other">S1!$Z$1</definedName><definedName name="Span">S1!$A$1:$A$1</definedName></definedNames>',
    ),
  );
}

describe('a name over one empty cell reads as that empty cell, as in Excel', () => {
  it('clearing the field: each formula reading the name computed as Excel does, unmarked', async () => {
    const out = await applyEditsDetailed(book(), [
      { kind: 'set', sheet: 'S1', addr: 'A1', input: '' },
    ]);
    const cells = (await parseXlsx(out.buffer)).sheets[0].cells;
    const value = (col: string) => cells[`1:${col.charCodeAt(0) - 64}`]?.value;
    expect(out.notRecalculated ?? []).toEqual([]);
    expect(value('B')).toBe(true);
    expect(value('C')).toBe(true);
    expect(value('D')).toBe(0);
    expect(value('E')).toBe('!');
    expect(value('F')).toBe(true);
    expect(value('G')).toBe(true);
    // a formula that is the name alone shows the empty cell as 0, as Excel's =A1 does
    expect(value('H')).toBe(0);
    expect(value('I')).toBe(true);
    expect(value('J')).toBe(0);
  });

  it('a name over a cell that holds something still reads it', async () => {
    const out = await applyEditsDetailed(book(), [
      { kind: 'set', sheet: 'S1', addr: 'A1', input: 'yz' },
    ]);
    const cells = (await parseXlsx(out.buffer)).sheets[0].cells;
    const value = (col: string) => cells[`1:${col.charCodeAt(0) - 64}`]?.value;
    expect(value('B')).toBe(false);
    expect(value('D')).toBe(2);
    expect(value('E')).toBe('yz!');
    expect(value('H')).toBe('yz');
  });
});
