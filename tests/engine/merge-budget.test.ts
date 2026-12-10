/**
 * The merge budget (review 8, item 7) and what every limit's refusal says to
 * do (item 14).
 */
import { describe, expect, it } from 'vitest';
import {
  checkMergeBudget,
  DEFAULT_LIMITS,
  EngineLimitError,
  type LimitCode,
  MERGE_CELLS,
  MergeBudgetError,
  mergeCount,
  mergeSize,
} from '../../src/engine/common/limits';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import type { CellModel, WorkbookModel } from '../../src/engine/xlsx/types';

/** A workbook of one sheet of `count` cells, each from `cell`; only what the budget reads. */
function sheetOf(count: number, cell: (i: number) => Partial<CellModel>): WorkbookModel {
  const cells: Record<string, CellModel> = {};
  for (let i = 0; i < count; i++) cells[`0,${i}`] = { r: i + 1, c: 1, value: null, ...cell(i) };
  return { sheets: [{ name: 'S1', cells }] } as unknown as WorkbookModel;
}

describe('the merge budget', () => {
  it('counts cells, each formula twice, and every 200 characters of text as one more', () => {
    const size = mergeSize(
      sheetOf(10, (i) =>
        i < 4 ? { formula: 'A1+1', value: 2 } : { value: i < 6 ? 'x'.repeat(198) : 7 },
      ),
    );
    // 4 formulas of 4 characters, 2 texts of 198
    expect(size).toEqual({ cells: 10, formulas: 4, characters: 16 + 396 });
    expect(mergeCount(size)).toBe(10 + 4 + 3);
  });

  it('refuses over the budget, by the largest of the three, in a sentence that says what to do', () => {
    const small = sheetOf(10, () => ({ value: 1 }));
    const large = sheetOf(100, (i) => ({ formula: `A${i}`, value: 1 }));
    expect(() => checkMergeBudget([small, small, small], 50)).not.toThrow();
    let error: unknown;
    try {
      checkMergeBudget([small, large, small], 150);
    } catch (thrown) {
      error = thrown;
    }
    expect(error).toBeInstanceOf(MergeBudgetError);
    // the server and the command line show it as they show any limit
    expect(error).toBeInstanceOf(EngineLimitError);
    const message = (error as Error).message;
    expect(message).toContain('100 cells, 100 of them formulas');
    expect(message).toContain('more than the 150 it handles');
    expect(message).toMatch(
      /can still be compared and reviewed; to merge them, make the draft’s changes in Excel on top of Main\.$/,
    );
  });

  it('is checked by the merge before any work', () => {
    // a model holding only cells: anything past the check would fail on what it lacks
    const over = sheetOf(MERGE_CELLS / 2 + 1, (i) => ({ formula: `B${i + 1}`, value: 0 }));
    const empty = sheetOf(0, () => ({}));
    expect(() => xlsxEngine.merge(empty, over, empty, {})).toThrow(MergeBudgetError);
  });

  it('lets a merge at the budget through to the merge itself', () => {
    const at = sheetOf(MERGE_CELLS, () => ({ value: 1 }));
    expect(() => checkMergeBudget([at, at, at], DEFAULT_LIMITS)).not.toThrow();
    expect(() =>
      checkMergeBudget([at, sheetOf(1, () => ({ value: 1 })), at], DEFAULT_LIMITS),
    ).not.toThrow();
  });
});

describe('the merge budget is one of the limits', () => {
  it('defaults to 300,000, and is a limit like the others', () => {
    expect(DEFAULT_LIMITS.mergeCells).toBe(300_000);
    expect(MERGE_CELLS).toBe(DEFAULT_LIMITS.mergeCells);
  });

  it('is read from the merge’s options: refused at a budget of a few cells, with the same sentence', () => {
    // a model holding only cells: a merge the budget let through would fail on what it lacks
    const three = sheetOf(3, (i) => ({ formula: `A${i + 1}`, value: 1 }));
    const empty = sheetOf(0, () => ({}));
    const limits = { ...DEFAULT_LIMITS, mergeCells: 5 };
    let error: unknown;
    try {
      xlsxEngine.merge(empty, three, empty, {}, { limits });
    } catch (thrown) {
      error = thrown;
    }
    expect(error).toBeInstanceOf(MergeBudgetError);
    expect(error).toBeInstanceOf(EngineLimitError);
    // the limit's own code, so the server names its setting
    expect((error as EngineLimitError).code).toBe('mergeCells');
    expect((error as EngineLimitError).limit).toBe(5);
    expect((error as EngineLimitError).actual).toBe(7);
    expect((error as Error).message).toBe(
      'The largest of the three workbooks is too large to merge: it has 3 cells, 3 of them formulas, and 6 characters of text, which a merge counts as 7 cells (each formula twice, every 200 characters as one more), more than the 5 it handles. The three can still be compared and reviewed; to merge them, make the draft’s changes in Excel on top of Main.',
    );
  });

  it('at a budget the merge is within, the merge goes past the check', () => {
    const three = sheetOf(3, (i) => ({ formula: `A${i + 1}`, value: 1 }));
    const empty = sheetOf(0, () => ({}));
    let error: unknown;
    try {
      xlsxEngine.merge(empty, three, empty, {}, { limits: { ...DEFAULT_LIMITS, mergeCells: 7 } });
    } catch (thrown) {
      error = thrown;
    }
    // past the check: whatever the hand-built model lacks fails, never the budget
    expect(error).not.toBeInstanceOf(MergeBudgetError);
  });
});

describe('every limit’s refusal', () => {
  it('ends with what to do', () => {
    for (const code of Object.keys(DEFAULT_LIMITS) as LimitCode[]) {
      const message = new EngineLimitError(code, 10, 11).message;
      expect(message, code).toMatch(
        /(then try again; whoever runs Countersign can raise the limit in its settings|open it in Excel, save it, and try again)\.$/,
      );
    }
  });
});
