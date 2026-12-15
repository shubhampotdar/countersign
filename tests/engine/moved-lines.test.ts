/**
 * There are no line moves: a column or row cut from one place and inserted
 * at another is read as deleted and inserted. Where the other side edited
 * the one cut, the merge asks, and its words say what happened, a move,
 * not only "deleted" (the twelfth review, should 5, as the coordinator
 * decided: a conflict with a true reason, never silent).
 */
import { describe, expect, it } from 'vitest';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { cellKey, type CellModel, type Workbook } from '../../src/engine/xlsx/types';

const VALUES: Record<string, number> = { Q1: 1, Q2: 2, Q3: 3 };

/** Sheet S: a header of `columns`, rows 2..4, each Q column's own values; `typed` over them. */
function book(columns: string[], typed: Record<string, number> = {}): Workbook {
  const cells: Record<string, CellModel> = {};
  columns.forEach((name, i) => {
    cells[cellKey(1, i + 1)] = { r: 1, c: i + 1, value: name };
    for (let r = 2; r <= 4; r++)
      cells[cellKey(r, i + 1)] = { r, c: i + 1, value: i ? r * VALUES[name] * 7 : `i${r}` };
  });
  for (const [at, value] of Object.entries(typed)) {
    const [r, c] = at.split(':').map(Number);
    cells[cellKey(r, c)] = { r, c, value };
  }
  return {
    sheets: [{ name: 'S', rowCount: 4, colCount: columns.length, cells }],
    names: [],
    tables: [],
    date1904: false,
    precisionAsDisplayed: false,
  };
}

const BASE = ['Item', 'Q1', 'Q2', 'Q3'];
const MOVED = ['Item', 'Q3', 'Q1', 'Q2'];

describe('a column cut and inserted elsewhere, edited by the other side', () => {
  it('the draft moves Q3 to B, Main edits it: a conflict that says it moved', () => {
    const result = mergeWorkbooks(book(BASE), book(BASE, { '3:4': 999 }), book(MOVED));
    expect(result.conflicts).toHaveLength(1);
    const [conflict] = result.conflicts;
    expect(conflict.kind).toBe('col-delete-edit');
    expect(conflict.description).toContain('removed this column');
    expect(conflict.description).toContain('inserted the same content as column B');
    expect(conflict.branch?.text).toBe('Column moved to B');
    expect(conflict.options.map((option) => option.label).join(' ')).toContain('column B');
  });

  it('Main moves it, the draft edits it: the same, the other way round', () => {
    const result = mergeWorkbooks(book(BASE), book(MOVED), book(BASE, { '3:4': 999 }));
    expect(result.conflicts).toHaveLength(1);
    expect(result.conflicts[0].description).toMatch(/^Main removed this column/);
    expect(result.conflicts[0].main?.text).toBe('Column moved to B');
  });

  it('a column deleted, nothing like it inserted: worded as a deletion', () => {
    const result = mergeWorkbooks(
      book(BASE),
      book(BASE, { '3:4': 999 }),
      book(['Item', 'Q1', 'Q2']),
    );
    expect(result.conflicts).toHaveLength(1);
    expect(result.conflicts[0].description).toContain('deleted this column');
    expect(result.conflicts[0].description).not.toContain('same content');
  });

  it('a copy the starting point already had is no move', () => {
    const twin = ['Item', 'Q1', 'Q3', 'Q3'];
    const result = mergeWorkbooks(
      book(twin),
      book(twin, { '3:4': 999 }),
      book(['Item', 'Q1', 'Q3']),
    );
    for (const conflict of result.conflicts)
      expect(conflict.description).not.toContain('same content');
  });
});
