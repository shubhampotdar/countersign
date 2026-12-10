/**
 * Recalculated values are Excel's: comparisons that Excel makes on 15
 * significant digits (10.1 + 20.2 = 30.3 is TRUE), the ROUND family on the
 * number as Excel holds it (ROUND(1.005,2) is 1.01), and a stored value kept
 * where the engine's agrees with it at those 15 digits.
 */
import { describe, expect, it } from 'vitest';
import { exponentOf } from '../../src/engine/xlsx/excel-rounding';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed, type CellEdit } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

/** One sheet: A1, B1 and C1 hold numbers, D1 the formula, with `cached` as Excel stored it. */
function sheet(a: number, b: number, c: number, formula: string, cached: string): Buffer {
  const boolean = /^(TRUE|FALSE)$/.test(cached);
  const text = !boolean && Number.isNaN(Number(cached));
  const type = boolean ? ' t="b"' : text ? ' t="str"' : '';
  const value = boolean ? (cached === 'TRUE' ? '1' : '0') : cached;
  const escaped = formula.replace(/"/g, '&quot;');
  return buildZip(
    oneSheet(
      `<sheetData><row r="1"><c r="A1"><v>${a}</v></c><c r="B1"><v>${b}</v></c><c r="C1"><v>${c}</v></c>` +
        `<c r="D1"${type}><f>${escaped}</f><v>${value}</v></c></row></sheetData>`,
    ),
  );
}

async function afterEdit(file: Buffer, edits: ReadonlyArray<readonly [string, string]>) {
  const out = await applyEditsDetailed(
    file,
    edits.map(([addr, input]): CellEdit => ({ kind: 'set', sheet: 'S1', addr, input })),
  );
  const model = await parseXlsx(out.buffer);
  return { value: model.sheets[0].cells['1:4']?.value, stale: out.notRecalculated ?? [] };
}

describe('recalculation agrees with Excel', () => {
  it.each([
    [
      'a check that the lines add up to the stated total',
      10,
      20,
      30.3,
      'IF(SUM(A1:B1)=C1,"OK","MISMATCH")',
      'MISMATCH',
      [
        ['A1', '10.1'],
        ['B1', '20.2'],
      ],
      'OK',
    ],
    ['an equality on a sum', 0.5, 0.2, 0, 'A1+B1=0.3', 'FALSE', [['A1', '0.1']], true],
    [
      'a balance that comes to nothing',
      0.7,
      0.6,
      0.1,
      'A1-B1-C1',
      '0',
      [
        ['A1', '0.5'],
        ['B1', '0.4'],
      ],
      0,
    ],
    ['ROUND of 1.005 to cents', 2, 0, 0, 'ROUND(A1,2)', '2', [['A1', '1.005']], 1.01],
    ['ROUND of a product, 1.15 × 1.1', 1, 1.1, 0, 'ROUND(A1*B1,2)', '1.1', [['A1', '1.15']], 1.27],
    ['ROUNDUP of 0.1 × 3', 0.2, 3, 0, 'ROUNDUP(A1*B1,1)', '0.6', [['A1', '0.1']], 0.3],
    ['ROUNDDOWN of 0.1 × 3', 0.2, 3, 0, 'ROUNDDOWN(A1*B1,1)', '0.6', [['A1', '0.1']], 0.3],
    ['ROUND to hundreds', 1, 0, 0, 'ROUND(A1,-2)', '0', [['A1', '1250']], 1300],
    ['ROUND of a negative half', 1, 0, 0, 'ROUND(A1,0)', '1', [['A1', '-2.5']], -3],
    ['INT of 0.29 × 100', 0.3, 100, 0, 'INT(A1*B1)', '30', [['A1', '0.29']], 29],
    ['TRUNC of 0.29 × 100', 0.3, 100, 0, 'TRUNC(A1*B1)', '30', [['A1', '0.29']], 29],
    ['MOD of 0.3 by 0.1', 0.5, 0.1, 0, 'MOD(A1,B1)', '0', [['A1', '0.3']], 0],
    ['FLOOR of 0.3 to 0.1', 0.5, 0.1, 0, 'FLOOR(A1,B1)', '0.5', [['A1', '0.3']], 0.3],
    ['CEILING of 0.3 to 0.1', 0.5, 0.1, 0, 'CEILING(A1,B1)', '0.5', [['A1', '0.3']], 0.3],
    // found by the oracle against Excel's stored values (recalc-excel.test.ts)
    ['CEILING to a multiple of 0', 1, 1, 0, 'CEILING(A1,B1)', '1', [['B1', '0']], 0],
    [
      'an equality past 13 digits',
      1,
      0,
      0,
      'A1=B1',
      'FALSE',
      [
        ['A1', '1.11111111111111'],
        ['B1', '1.1111111111111'],
      ],
      false,
    ],
    ['TEXT as a percentage', 1, 0, 0, 'TEXT(A1,"0%")', '100%', [['A1', '2']], '200%'],
    [
      'TEXT with thousands',
      1,
      0,
      0,
      'TEXT(A1,"$#,##0.00")',
      '$1.00',
      [['A1', '1234.5']],
      '$1,234.50',
    ],
    [
      'TEXT with a month name',
      1,
      0,
      0,
      'TEXT(A1,"mmmm yyyy")',
      'January 1900',
      [['A1', '45000']],
      'March 2023',
    ],
    ['the first day of 1900', 1, 1, 1, 'DATE(A1,B1,C1)', '367', [['A1', '1900']], 1],
    // a number made text is written as Excel's General writes it, to 15 significant digits (review 7, S5);
    // & is written &amp; in the sheet's XML
    [
      'a sum put in a label',
      2,
      0,
      0,
      '"Total: "&amp;A1',
      'Total: 2',
      [['A1', '=0.1+0.2']],
      'Total: 0.3',
    ],
    ['the length of a third', 2, 0, 0, 'LEN(A1)', '1', [['A1', '=1/3']], 17],
    [
      'a large number in text',
      2,
      0,
      0,
      '"x"&amp;A1',
      'x2',
      [['A1', '100000000000000000000']],
      'x1E+20',
    ],
    ['CONCATENATE of a sum', 2, 0, 0, 'CONCATENATE("x",A1)', 'x2', [['A1', '=0.1+0.2']], 'x0.3'],
    [
      'sixteen digits in text',
      2,
      0,
      0,
      '"x"&amp;A1',
      'x2',
      [['A1', '=1234567890123456*10']],
      'x1.23456789012346E+16',
    ],
    ['a day before March 1900', 1, 0, 0, 'DAY(A1)', '1', [['A1', '59']], 28],
    [
      'an empty cell through a formula, counted as 0',
      2,
      0,
      0,
      'AVERAGE(A1,C1)',
      '1',
      [
        ['A1', '4'],
        ['C1', '=E1'],
      ],
      2,
    ],
  ] as const)('%s', async (_label, a, b, c, formula, cached, edits, excel) => {
    const { value, stale } = await afterEdit(sheet(a, b, c, formula, cached), [...edits]);
    expect(stale).toEqual([]);
    expect(value).toEqual(excel);
  });

  it('marks a small number made text, whose form in Excel is not certain', async () => {
    const { stale } = await afterEdit(sheet(2, 0, 0, '"x"&amp;A1', 'x2'), [['A1', '0.000001']]);
    expect(stale).toEqual(["'S1'!D1"]);
  });

  it('marks a sum with empty text in it, which is #VALUE! in Excel, instead of counting the text as 0', async () => {
    const { value, stale } = await afterEdit(sheet(1, 1, 0, 'A1+B1', '2'), [['B1', '=""']]);
    expect(stale).toEqual(["'S1'!D1"]);
    expect(value).toBe(2);
  });

  it('reads an error constant as that error, not as a blank', async () => {
    const file = buildZip(
      oneSheet(
        '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1" t="e"><v>#N/A</v></c>' +
          '<c r="D1" t="e"><f>A1+B1</f><v>#N/A</v></c><c r="E1"><f>ISNA(B1)</f><v>0</v></c></row></sheetData>',
      ),
    );
    const out = await applyEditsDetailed(file, [
      { kind: 'set', sheet: 'S1', addr: 'A1', input: '5' },
    ]);
    const cells = (await parseXlsx(out.buffer)).sheets[0].cells;
    expect(cells['1:4']?.value).toEqual({ error: '#N/A' });
    expect(out.notRecalculated ?? []).toEqual([]);
  });

  it('keeps Excel’s value, marked, for a function the engine computes otherwise (T)', async () => {
    const { value, stale } = await afterEdit(sheet(1, 0, 0, 'T(A1)', '0'), [['A1', '5']]);
    expect(stale).toEqual(["'S1'!D1"]);
    expect(value).toBe(0);
  });

  it('keeps the value Excel stored where the engine’s agrees with it at 15 significant digits', async () => {
    // Excel stores 0.1 + 0.2 to the last bit; editing C1, which the sum does not read, recalculates it
    const file = sheet(0.1, 0.2, 5, 'A1+B1', '0.30000000000000004');
    const out = await applyEditsDetailed(file, [
      { kind: 'set', sheet: 'S1', addr: 'C1', input: '6' },
    ]);
    const model = await parseXlsx(out.buffer);
    expect(model.sheets[0].cells['1:4']?.value).toBe(0.30000000000000004);
    // an edit that changes it replaces it
    const changed = await afterEdit(file, [['A1', '0.2']]);
    expect(changed.value).toBeCloseTo(0.4, 15);
  });
});

describe('fifteen nines stay fifteen nines (review 8, item 12)', () => {
  it.each([
    '999999999999999',
    '9999999999.99999',
    '99999999999999.9',
    '999999.999999999',
    '-999999999999999',
  ])('A1*1 of %s is that number, not the next power of ten', async (typed) => {
    const { value, stale } = await afterEdit(sheet(1, 0, 0, 'A1*1', '1'), [['A1', typed]]);
    expect(stale).toEqual([]);
    expect(value).toBe(Number(typed));
  });

  it('finds the power of ten at or below a number exactly', () => {
    expect(exponentOf(999_999_999_999_999)).toBe(14);
    expect(exponentOf(1e15)).toBe(15);
    expect(exponentOf(0.000999999999999999)).toBe(-4);
    expect(exponentOf(1e-4)).toBe(-4);
    expect(exponentOf(7)).toBe(0);
  });
});
