/**
 * A volatile function reached through a defined name is volatile too
 * (review 7): its stored value is of another moment, so calibration gives it
 * no verdict, as it gives none to TODAY() written in the formula. Before, the
 * formula was held to the value stored on another day, failed, and kept it,
 * marked, where the same formula written out was recalculated.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

/** A1 an input; B1 the formula, stored as on another day; names `Stamp` (TODAY()) and `Later` (Stamp+1). */
const book = (formula: string, stored: number): Buffer =>
  buildZip(
    oneSheet(
      `<sheetData><row r="1"><c r="A1"><v>5</v></c><c r="B1"><f>${formula}</f><v>${stored}</v></c></row></sheetData>`,
      '<definedNames><definedName name="Later">Stamp+1</definedName><definedName name="Stamp">TODAY()</definedName></definedNames>',
    ),
  );

describe('a volatile function through a name', () => {
  it.each([
    ['written out', 'TODAY()-TODAY()+A1*2'],
    ['through a name', 'Stamp-Stamp+A1*2'],
    ['through a name in a name', 'Later-Later+A1*2'],
  ])('%s: recalculated, not held to another day’s value', async (_how, formula) => {
    const out = await applyEditsDetailed(book(formula, 999), [
      { kind: 'set', sheet: 'S1', addr: 'A1', input: '6' },
    ]);
    expect((await parseXlsx(out.buffer)).sheets[0].cells['1:2']?.value).toBe(12);
    expect(out.notRecalculated ?? []).toEqual([]);
  });
});

describe('the diff of a volatile function through a name', () => {
  it.each([
    ['written out', 'TODAY()+A1'],
    ['through a name', 'Stamp+A1'],
    ['through a name in a name', 'Later+A1'],
  ])('%s: a value of another day is not a recalculated change', async (_how, formula) => {
    const [before, after] = await Promise.all(
      [45000, 45001].map((stored) => parseXlsx(book(formula, stored))),
    );
    expect(xlsxEngine.diff(before, after).counts.recalc).toBe(0);
  });
});
