/**
 * Find in a comparison whose workbooks are at hand folds letters as the server's search does, and as
 * a browser's find does (sixteenth server look): any case, and no accents. "istanbul" finds
 * "İstanbul", "strasse" finds "Straße", "cafe" finds "Café", and the other way round.
 */
import { describe, expect, it } from 'vitest';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import type { SheetModel } from '../../src/engine/browser';
import type { SheetDiff } from '../../src/shared/api/engine';
import { findLocally } from '../../src/web/components/xlsx-diff/find-in-sheet';

const words = ['İstanbul office', 'Straße 4', 'Café rent', 'cafe float', 'Other'];
const SHEET: SheetModel = {
  name: 'Leases',
  rowCount: words.length,
  colCount: 1,
  cells: Object.fromEntries(
    words.map((text, i) => [`${i + 1}:1`, { r: i + 1, c: 1, value: text, text }]),
  ),
} as unknown as SheetModel;
// as the page has it: the server's JSON
const diff = JSON.parse(
  JSON.stringify(diffWorkbooks({ sheets: [SHEET] }, { sheets: [SHEET] }).sheets[0]),
) as SheetDiff;
const found = (looked: string): number[] =>
  findLocally(diff, SHEET, SHEET, looked).places.map((place) => place.r);

describe('find folds letters as the server does', () => {
  it('in any case, without accents', () => {
    expect(found('istanbul')).toEqual([1]);
    expect(found('strasse')).toEqual([2]);
    expect(found('cafe')).toEqual([3, 4]);
    expect(found('CAFÉ')).toEqual([3, 4]);
  });
});
