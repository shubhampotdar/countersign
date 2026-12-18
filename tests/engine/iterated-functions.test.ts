/**
 * Functions Excel computes by iterating to a tolerance (recalc.ts ITERATED),
 * XIRR and the inverse distributions:
 * Excel's result is where its own iteration stopped, which the engine does
 * not reproduce to 15 digits (XIRR in the 200-workbook calibration: Excel
 * 0.10699663758277894, the exact rate 0.10699663867161531). A formula using
 * one keeps Excel's value, marked, when an edit feeds it. So does ISFORMULA
 * or FORMULATEXT given a reference INDEX returns, which the engine reads as
 * #N/A (CERS3's Validator, Excel TRUE); over a cell written out it is computed.
 */
import { describe, expect, it } from 'vitest';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

/** A1:A4 cash flows, B1:B4 their dates; C1 the formula, holding `stored`; the edit sets A1. */
function book(formula: string, stored: string): Buffer {
  const rows = [-1000, 300, 400, 500].map(
    (flow, k) =>
      `<row r="${k + 1}"><c r="A${k + 1}"><v>${flow}</v></c><c r="B${k + 1}"><v>${45000 + 365 * k}</v></c>` +
      (k === 0 ? `<c r="C1"><f>${formula}</f><v>${stored}</v></c>` : '') +
      `</row>`,
  );
  return buildZip(oneSheet(`<sheetData>${rows.join('')}</sheetData>`));
}

async function edited(formula: string, stored: string) {
  const out = await applyEditsDetailed(book(formula, stored), [
    { kind: 'set', sheet: 'S1', addr: 'A1', input: '-900' },
  ]);
  const model = await parseXlsx(out.buffer);
  return { value: model.sheets[0].cells['1:3']?.value, marked: out.notRecalculated ?? [] };
}

// each stored value is the engine's own on the file's inputs, so calibration passes it: only
// the function can mark the formula
describe('a function Excel iterates keeps Excel’s value, marked, when an edit feeds it', () => {
  it.each([
    ['XIRR(A1:A4,B1:B4)', '0.0889633946933448'],
    ['_xlfn.T.INV(0.975,-A1/100)', '2.22813884246865'],
    ['_xlfn.CHISQ.INV(0.95,-A1/100)', '18.3070380532751'],
    // built on the t inverse (the twenty-third review, should 5)
    ['_xlfn.CONFIDENCE.T(0.05,1,-A1/100)', '0.7153569045225003'],
    ['ROUND(XIRR(A1:A4,B1:B4),4)*100', '8.9'],
  ])('=%s', async (formula, stored) => {
    const { value, marked } = await edited(formula, stored);
    expect(marked).toEqual(["'S1'!C1"]);
    expect(value).toBe(Number(stored));
  });

  it('IRR and RATE, which Excel iterates to the last digit (financial.test.ts), are computed', async () => {
    const irr = await edited('IRR(A1:A4)', '0.0889633946933448');
    expect(irr.marked).toEqual([]);
    expect(irr.value).toBeGreaterThan(0.0889633946933448);
    const rate = await edited('RATE(3,400,A1)', '0.097010257403273');
    expect(rate.marked).toEqual([]);
    expect(rate.value).toBeGreaterThan(0.097010257403273);
  });

  it('a closed-form function is computed: NPV and MIRR', async () => {
    const npv = await edited('NPV(0.1,A2:A4)+A1', '-21.0368144252442');
    expect(npv.marked).toEqual([]);
    expect(npv.value).toBeCloseTo(-900 + 300 / 1.1 + 400 / 1.21 + 500 / 1.331, 9);
    const mirr = await edited('MIRR(A1:A4,0.1,0.1)', '0.092231771080141');
    expect(mirr.marked).toEqual([]);
    expect(mirr.value).toBeCloseTo((1303 / 900) ** (1 / 3) - 1, 12);
  });
});

describe('ISFORMULA and FORMULATEXT given a reference a function returns', () => {
  it('over INDEX, typed anew: not computed, marked', async () => {
    const out = await applyEditsDetailed(book('A1', '-1000'), [
      { kind: 'set', sheet: 'S1', addr: 'D1', input: '=OR(ISFORMULA(INDEX(A1:A4,1,1)),A1<0)' },
    ]);
    expect(out.notRecalculated ?? []).toEqual(["'S1'!D1"]);
  });

  it('over a cell written out: computed', async () => {
    const { value, marked } = await edited('IF(_xlfn.ISFORMULA(A1),1,A1)', '-1000');
    expect(marked).toEqual([]);
    expect(value).toBe(-900);
  });
});
