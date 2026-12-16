/**
 * What the merge's speed work keeps, and what it must never share. A
 * package is reused only for the exact bytes object read again, never for
 * other bytes that look alike; a sheet's cells are listed once only within a
 * pass that writes none, and a write inside one refuses the pass.
 */
import { describe, expect, it } from 'vitest';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { cellList, ListedCellsWritten, listingCells } from '../../src/engine/xlsx/types';
import type { SheetModel } from '../../src/engine/xlsx/types';
import { readWorkbook } from '../../src/engine/xlsx/workbook-package';
import { itemParts } from './builders/items';
import { buildZip, type RawEntry } from './builders/zip';

const pad = (name: string, size: number): RawEntry => ({
  name,
  content: `<pad>${'x'.repeat(size)}</pad>`,
  stored: true,
});

/**
 * A workbook whose only difference from its twin is one amount, in the middle:
 * a stored part of 2 KB before it, so the first kilobyte is alike, and forty
 * parts after it with long names, so the directory's last kilobyte holds none
 * of the sheet's sizes or checksums.
 */
function twin(amount: number): Buffer {
  const parts = itemParts({
    sheets: [
      {
        name: 'S',
        rows: [
          ['Name', 'Amount'],
          ['A', amount],
        ],
      },
    ],
  });
  return buildZip([
    pad('customXml/a-first-part-of-padding.xml', 2048),
    ...parts.map((part) => ({ ...part, stored: true })),
    ...Array.from({ length: 40 }, (_, i) =>
      pad(`customXml/padding-part-with-a-long-name-${String(i).padStart(3, '0')}.xml`, 8),
    ),
  ]);
}

describe('the package read once per bytes object', () => {
  it('two files of one length and the same first and last kilobyte are read apart', async () => {
    const [one, two] = [twin(111), twin(222)];
    expect(one.length).toBe(two.length);
    expect(one.subarray(0, 1024).equals(two.subarray(0, 1024))).toBe(true);
    expect(one.subarray(-1024).equals(two.subarray(-1024))).toBe(true);
    expect(one.equals(two)).toBe(false);
    expect(readWorkbook(one, DEFAULT_LIMITS)).not.toBe(readWorkbook(two, DEFAULT_LIMITS));
    const [a, b] = await Promise.all([xlsxEngine.parse(one), xlsxEngine.parse(two)]);
    expect(a.sheets[0].cells['2:2'].value).toBe(111);
    expect(b.sheets[0].cells['2:2'].value).toBe(222);
  });

  it('the same bytes object under the same limits is the same package; other limits read again', () => {
    const one = twin(111);
    const pkg = readWorkbook(one, DEFAULT_LIMITS);
    expect(readWorkbook(one, DEFAULT_LIMITS)).toBe(pkg);
    expect(readWorkbook(one, { ...DEFAULT_LIMITS })).not.toBe(pkg);
    // a copy of the bytes is another object: read for itself
    expect(readWorkbook(Buffer.from(one), DEFAULT_LIMITS)).not.toBe(pkg);
  });
});

const sheet = (): Pick<SheetModel, 'cells'> => ({
  cells: {
    '1:1': { r: 1, c: 1, value: 1 },
    '1:2': { r: 1, c: 2, value: 2 },
  } as SheetModel['cells'],
});

describe('cells listed once within a pass that writes none', () => {
  it('a pass that only reads gets one list per sheet, and its result', () => {
    const one = sheet();
    const result = listingCells(() => {
      expect(cellList(one)).toBe(cellList(one));
      return cellList(one).length;
    });
    expect(result).toBe(2);
    // outside a pass, a new list each time
    expect(cellList(one)).not.toBe(cellList(one));
  });

  it('a listed cell written during the pass refuses it', () => {
    const one = sheet();
    expect(() =>
      listingCells(() => {
        cellList(one);
        one.cells['1:1'] = { r: 1, c: 1, value: 9 } as SheetModel['cells'][string];
      }),
    ).toThrow(ListedCellsWritten);
  });

  it('a cell added to or removed from a listed record refuses it', () => {
    const added = sheet();
    expect(() =>
      listingCells(() => {
        cellList(added);
        added.cells['2:1'] = { r: 2, c: 1, value: 3 } as SheetModel['cells'][string];
      }),
    ).toThrow(ListedCellsWritten);
    const removed = sheet();
    expect(() =>
      listingCells(() => {
        cellList(removed);
        delete removed.cells['1:2'];
      }),
    ).toThrow(ListedCellsWritten);
  });

  it('a record the pass never listed may be written', () => {
    const [listed, other] = [sheet(), sheet()];
    expect(
      listingCells(() => {
        cellList(listed);
        other.cells['1:1'] = { r: 1, c: 1, value: 9 } as SheetModel['cells'][string];
        return 'done';
      }),
    ).toBe('done');
  });
});
