/**
 * The workbook diff view's change list (src/web/components/xlsx-diff/items.ts):
 * the entries a diff produces, what Previous/Next steps through, and which
 * entry a cell belongs to, on real workbooks diffed by the engine.
 */
import { beforeAll, describe, expect, it } from 'vitest';
import { diffWorkbooks, type WorkbookDiff } from '../../src/engine/xlsx/diff';
import {
  changeItems,
  itemAt,
  itemKey,
  navigableItems,
  navPosText,
  selectionFor,
  stepIndex,
  type ChangeItem,
} from '../../src/web/components/xlsx-diff/items';
import type { KindKey } from '../../src/shared/kinds';
import { model } from '../helpers';

let diff: WorkbookDiff;
let items: ChangeItem[];

beforeAll(async () => {
  const before = await model({
    Model: [
      ['Item', 'Value'],
      ['Rent', 100],
      ['Opex', 40],
      ['NOI', '=B2-B3'],
      ['Yield', '=B4/1000'],
      ['Margin', '=B4/B2'],
    ],
    Costs: [
      ['Cost', 'Amount'],
      ['A', 1],
      ['B', 2],
      ['C', 3],
    ],
    Notes: [['Note'], ['First']],
  });
  // Rent edited, a Fees row inserted, NOI's formula changed, Yield only recalculated,
  // Margin typed over; row B deleted from Costs; Notes replaced by Extra
  const after = await model({
    Model: [
      ['Item', 'Value'],
      ['Rent', 120],
      ['Fees', 5],
      ['Opex', 40],
      ['NOI', '=B2-B4-B3'],
      ['Yield', '=B5/1000'],
      ['Margin', 0.5],
    ],
    Costs: [
      ['Cost', 'Amount'],
      ['A', 1],
      ['C', 3],
    ],
    Extra: [['New']],
  });
  diff = diffWorkbooks(before, after);
  items = changeItems(diff);
});

const kinds = (list: ChangeItem[]): KindKey[] => list.map((item) => item.kind);

describe('changeItems', () => {
  it('lists each sheet in turn: rows and columns first, then runs of cells', () => {
    expect(items.map(itemKey)).toEqual([
      '0:row-inserted:3',
      '0:run:B2',
      '0:run:B5',
      '0:run:B6',
      '0:run:B7',
      '1:row-deleted:3',
      '2:sheetsAdded',
      '3:sheetsRemoved',
    ]);
  });

  it('gives a value typed over a formula its own kind', () => {
    expect(kinds(items)).toEqual([
      'rowsInserted',
      'input',
      'formula',
      'recalc',
      'hardcoded',
      'rowsDeleted',
      'sheetsAdded',
      'sheetsRemoved',
    ]);
  });
});

describe('navigableItems', () => {
  it('skips recalculated cells unless that filter is on', () => {
    expect(kinds(navigableItems(items, new Set()))).not.toContain('recalc');
    expect(kinds(navigableItems(items, new Set<KindKey>(['recalc'])))).toEqual(['recalc']);
  });

  it('keeps only the kinds a filter names', () => {
    expect(kinds(navigableItems(items, new Set<KindKey>(['input', 'rowsDeleted'])))).toEqual([
      'input',
      'rowsDeleted',
    ]);
  });
});

describe('selectionFor', () => {
  it("selects a run's first cell and the start of an inserted or deleted row", () => {
    expect(items.map((item) => selectionFor(item, diff.sheets))).toEqual([
      { r: 3, c: 1, side: 'new' },
      { r: 2, c: 2, side: 'new' },
      { r: 5, c: 2, side: 'new' },
      { r: 6, c: 2, side: 'new' },
      { r: 7, c: 2, side: 'new' },
      // a deleted row exists only on the old side
      { r: 3, c: 1, side: 'old' },
      null,
      null,
    ]);
  });
});

describe('itemAt', () => {
  it('finds the run that holds a changed cell', () => {
    expect(itemAt(items, diff.sheets, { sheet: 'Model', r: 5, c: 2 })?.kind).toBe('formula');
  });

  it('finds an inserted row on the new side and a deleted row on the old side', () => {
    expect(itemAt(items, diff.sheets, { sheet: 'Model', r: 3, c: 2 })?.kind).toBe('rowsInserted');
    expect(itemAt(items, diff.sheets, { sheet: 'Costs', r: 3, c: 1, side: 'old' })?.kind).toBe(
      'rowsDeleted',
    );
    expect(itemAt(items, diff.sheets, { sheet: 'Costs', r: 3, c: 1 })).toBeUndefined();
  });

  it('finds an added or removed sheet by its top-left cell', () => {
    expect(itemAt(items, diff.sheets, { sheet: 'Extra', r: 1, c: 1 })?.kind).toBe('sheetsAdded');
    expect(itemAt(items, diff.sheets, { sheet: 'Notes', r: 1, c: 1, side: 'old' })?.kind).toBe(
      'sheetsRemoved',
    );
  });

  it('finds nothing at a cell that did not change', () => {
    expect(itemAt(items, diff.sheets, { sheet: 'Model', r: 1, c: 1 })).toBeUndefined();
  });
});

describe('Previous and Next', () => {
  it('wraps around at both ends', () => {
    expect(stepIndex(4, 1, 5)).toBe(0);
    expect(stepIndex(0, -1, 5)).toBe(4);
    expect(stepIndex(2, 1, 5)).toBe(3);
  });

  it('starts from the first or the last entry when none is current', () => {
    expect(stepIndex(-1, 1, 5)).toBe(0);
    expect(stepIndex(-1, -1, 5)).toBe(4);
  });

  it('says where it is, how many there are, or that there are none', () => {
    expect(navPosText(2, 12, false)).toBe('3 of 12');
    expect(navPosText(-1, 12, false)).toBe('12 changes');
    expect(navPosText(-1, 0, false)).toBe('no changes');
  });
});
