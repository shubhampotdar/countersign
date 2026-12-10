/**
 * Pure helpers of the web pages: reading a link to a cell on the Changes tab,
 * the change count on its tab, and how inserting or deleting a row moves the
 * rows of the in-browser editor.
 */
import { describe, expect, it } from 'vitest';
import { colLetters, columnNumber } from '../../src/web/components/sheet-grid/addresses';
import { focusFromParams } from '../../src/web/pages/change-request/ChangesTab';
import { changeCount } from '../../src/web/pages/change-request/counts';
import { kindChips } from '../../src/shared/kinds';
import { shiftedRow } from '../../src/web/pages/editor/sheet-edits';

describe('links to a cell on the Changes tab', () => {
  it('reads column letters as Excel numbers them', () => {
    expect(columnNumber('A')).toBe(1);
    expect(columnNumber('Z')).toBe(26);
    expect(columnNumber('AA')).toBe(27);
    expect(columnNumber('DQ')).toBe(121);
    expect(colLetters(columnNumber('XFD'))).toBe('XFD');
  });

  it('reads a cell from row and column numbers, on the new side by default', () => {
    expect(focusFromParams(new URLSearchParams('sheet=Model&r=7&c=3'))).toEqual({
      sheet: 'Model',
      r: 7,
      c: 3,
      side: 'new',
    });
  });

  it('prefers an A1 address, and keeps a link to something deleted on the old side', () => {
    expect(focusFromParams(new URLSearchParams('sheet=Rent%20roll&addr=AB12&side=old'))).toEqual({
      sheet: 'Rent roll',
      r: 12,
      c: 28,
      side: 'old',
    });
  });

  it('points nowhere without a sheet', () => {
    expect(focusFromParams(new URLSearchParams('block=4'))).toBeNull();
  });
});

describe('changeCount', () => {
  it('takes the server’s count of every change, items included, when it gives one', () => {
    const counts = {
      modified: 1,
      inserted: 0,
      deleted: 0,
      moved: 0,
      wordsAdded: 3,
      wordsRemoved: 1,
      items: 2,
      changes: 3,
    };
    expect(changeCount(counts, 'changed')).toBe(3);
  });

  it('counts what someone changed in a workbook, leaving out recalculated cells', () => {
    const counts = {
      input: 2,
      formula: 1,
      hardcoded: 1,
      recalc: 40,
      format: 1,
      rowsInserted: 1,
      rowsDeleted: 0,
      colsInserted: 0,
      colsDeleted: 1,
      sheetsAdded: 0,
      sheetsRemoved: 0,
      sheetsRenamed: 1,
      sheetsChanged: 2,
    };
    // typed-over formulas are already among the formula changes, and changed sheets are counted by what changed in them
    expect(changeCount(counts, 'changed')).toBe(7);
  });

  it('counts changed, added, removed and moved paragraphs in a document', () => {
    const counts = {
      modified: 3,
      inserted: 1,
      deleted: 2,
      moved: 1,
      wordsAdded: 30,
      wordsRemoved: 12,
    };
    expect(changeCount(counts, 'changed')).toBe(7);
  });
});

describe('kindChips', () => {
  it('counts the other items changed (names, notes, headers) as a kind of their own', () => {
    const chips = kindChips('docx', { modified: 1, items: 2 });
    expect(chips.map((chip) => chip.text)).toEqual(['1 paragraph edited', '2 other items changed']);
  });
});

describe('shiftedRow', () => {
  it('moves the row at the insertion point and every row below it down one', () => {
    expect(shiftedRow(4, 5, 1)).toBe(4);
    expect(shiftedRow(5, 5, 1)).toBe(6);
    expect(shiftedRow(9, 5, 1)).toBe(10);
  });

  it('drops the deleted row and moves the rows below it up one', () => {
    expect(shiftedRow(4, 5, -1)).toBe(4);
    expect(shiftedRow(5, 5, -1)).toBeNull();
    expect(shiftedRow(9, 5, -1)).toBe(8);
  });
});
