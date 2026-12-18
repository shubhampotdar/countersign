/**
 * Excel makes a sum or difference whose operands agree to 15 significant
 * digits 0 only when it is the formula's last operation (excel-rounding.ts
 * lastOperationRounding): =0.5-0.4-0.1 is 0, while =(0.5-0.4-0.1)*1,
 * =(0.5-0.4-0.1) and =SUM(0.5,-0.4,-0.1) keep the remainder. HyperFormula
 * zeroed at every + and - and in SUM, and only within 1e-15 of the left
 * operand, so Annex 5f's =AK5-SUM($J$5:$M$5) gave 0.0000067 (the round-20
 * census). Comparisons keep their tolerance: =0.1+0.2=0.3 is TRUE.
 */
import { HyperFormula } from 'hyperformula';
import { afterEach, describe, expect, it } from 'vitest';
import { config } from '../../src/engine/xlsx/recalc';

const engines: HyperFormula[] = [];
afterEach(() => {
  for (const hf of engines.splice(0)) hf.destroy();
});

/** The value of `formula` in H1 over a sheet holding `grid`. */
function value(formula: string, grid: unknown[][] = [[]]): unknown {
  const rows = grid.map((row) => [...row]);
  rows[0][7] = formula;
  const hf = HyperFormula.buildFromArray(rows as never, config(false));
  engines.push(hf);
  const got = hf.getCellValue({ sheet: 0, row: 0, col: 7 });
  return typeof got === 'object' && got !== null && 'type' in got ? `#${String(got.type)}` : got;
}

const REMAINDER = 0.5 - 0.4 - 0.1; // -2.7755575615628914e-17

describe('a near-equal sum or difference is 0 as the last operation, as in Excel', () => {
  it.each([
    ['=0.5-0.4-0.1', 0],
    ['=0.1+0.2-0.3', 0],
    ['=1-0.9-0.1', 0],
    ['=-0.1+0.1', 0],
  ])('%s is %s', (formula, expected) => {
    expect(value(formula)).toBe(expected);
  });

  it.each([['=(0.5-0.4-0.1)*1'], ['=(0.5-0.4-0.1)'], ['=SUM(0.5,-0.4,-0.1)']])(
    '%s keeps the remainder',
    (formula) => {
      expect(value(formula)).toBeCloseTo(REMAINDER, 30);
      expect(value(formula)).not.toBe(0);
    },
  );

  it('Annex 5f: a total less the sum of its parts, both 5.7 billion and alike to 15 digits, is 0', () => {
    const grid = [
      [
        74554453.5913067, 2498200350.057112, 115251518.9975323, 3015777941.9728765,
        5703784264.618832,
      ],
    ];
    expect(value('=E1-SUM(A1:D1)', grid)).toBe(0);
    // inside another operation the remainder stays, as Excel keeps it
    expect(value('=(E1-SUM(A1:D1))*1', grid)).not.toBe(0);
  });

  it('a real difference is kept, however small beside its operands', () => {
    expect(value('=1000000000000-999999999999.99')).toBeCloseTo(0.01, 4);
    expect(value('=1.00000000000001-1')).not.toBe(0);
  });

  it('comparisons keep their tolerance', () => {
    expect(value('=0.1+0.2=0.3')).toBe(true);
    expect(value('=1.11111111111111=1.1111111111111')).toBe(false);
  });

  it('text, errors and arrays as HyperFormula combines them', () => {
    expect(value('="1"+2')).toBe(3);
    expect(value('=1+"a"')).toBe('#VALUE');
    expect(value('=SUM({0.5,0.1}-{0.4,0.1})')).toBeCloseTo(0.1, 12);
  });
});
