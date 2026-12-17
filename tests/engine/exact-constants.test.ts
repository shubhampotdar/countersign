/**
 * Two constants are the same only if they are the same number (review 7, M1).
 * A cent on 12,345,678.90 or a unit on a billion was within the relative
 * tolerance once used for every comparison, so an edit did not write it, the
 * diff said nothing, a merge dropped it and the self-check passed. A
 * tolerance is for a formula's value only, and there it is Excel's 15
 * significant digits.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { sameComputed, sameConstant } from '../../src/engine/xlsx/values';
import { itemWorkbook } from './builders/items';

const book = (a1: number, a2 = 100): Buffer =>
  itemWorkbook({ sheets: [{ name: 'S', rows: [[a1], [a2]] }] });

const A1 = async (bytes: Buffer): Promise<unknown> =>
  (await parseXlsx(bytes)).sheets[0].cells['1:1']?.value;

describe.each([
  ['a cent on 12,345,678.90', 12_345_678.9, 12_345_678.91],
  ['a unit on a billion', 1_000_000_000, 1_000_000_001],
])('%s', (_name, was, now) => {
  it('is written by an edit', async () => {
    const out = await applyEditsDetailed(book(was), [
      { kind: 'set', sheet: 'S', addr: 'A1', input: String(now) },
    ]);
    expect(await A1(out.buffer)).toBe(now);
  });

  it('is an input in the diff', async () => {
    const diff = xlsxEngine.diff(await parseXlsx(book(was)), await parseXlsx(book(now)));
    expect(diff.counts.input).toBe(1);
  });

  it('is carried by a merge, and the self-check holds the merged file to it', async () => {
    const [base, main, draft] = [book(was), book(was, 200), book(now)];
    const result = xlsxEngine.merge(
      await parseXlsx(base),
      await parseXlsx(main),
      await parseXlsx(draft),
      {},
    );
    const written = await result.write({ base, main, branch: draft });
    expect(await A1(written.buffer)).toBe(now);
    expect(result.selfCheck(await parseXlsx(written.buffer)).ok).toBe(true);
    // the merged file without the draft's change fails the check
    expect(result.selfCheck(await parseXlsx(main)).ok).toBe(false);
  });
});

// E3's calibration takes these for the same value (recalc.ts withinLastDigit); a diff or a merge never
// does (coordinator). Typed, a number keeps 15 digits, so only a file can hold the second
describe('one bit past half way at the 16th digit', () => {
  const [was, now] = [0.485_610_210_285_321_5, 0.485_610_210_285_321_53];

  it('is an input in the diff', async () => {
    const diff = xlsxEngine.diff(await parseXlsx(book(was)), await parseXlsx(book(now)));
    expect(diff.counts.input).toBe(1);
  });

  it('is carried by a merge, and the self-check holds the merged file to it', async () => {
    const [base, main, draft] = [book(was), book(was, 200), book(now)];
    const result = xlsxEngine.merge(
      await parseXlsx(base),
      await parseXlsx(main),
      await parseXlsx(draft),
      {},
    );
    const written = await result.write({ base, main, branch: draft });
    expect(await A1(written.buffer)).toBe(now);
    expect(result.selfCheck(await parseXlsx(main)).ok).toBe(false);
  });
});

describe('the two rules', () => {
  it('constants: the same number only', () => {
    expect(sameConstant(12_345_678.9, 12_345_678.91)).toBe(false);
    expect(sameConstant(0.1 + 0.2, 0.3)).toBe(false);
    expect(sameConstant(5, 5)).toBe(true);
    expect(sameConstant(null, '')).toBe(true);
  });

  it('a formula’s value: Excel’s 15 significant digits', () => {
    expect(sameComputed(0.1 + 0.2, 0.3)).toBe(true);
    expect(sameComputed(12_345_678.9, 12_345_678.91)).toBe(false);
    expect(sameComputed(1e-20, 2e-20)).toBe(false);
  });
});
