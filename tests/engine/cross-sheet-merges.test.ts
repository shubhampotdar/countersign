/**
 * The cross-sheet property, extended to merges (the ninth review, item 3):
 * one side moves what a sheet's formulas read on another sheet, the other
 * side edits those formulas or the lines they read, and the merge asks only
 * where both really changed a cell. A reference shifted by a side's own
 * delete is that side's formula moved, not edited (formula.ts `onlyMoved`),
 * in the diff, the conflict finder and what is recalculated alike.
 *
 * S1 holds data (labels in A when generated so, 10·r in B, 100·r in C);
 * S2 row i reads S1!B(i+1)·2 (labels in A when generated so); S3 is
 * unrelated. One side (the mover) inserts or deletes a row or a column of S1,
 * renames S1, adds a sheet or deletes S3. The other (the editor) does
 * nothing, edits a reading cell (·3), re-points it at another row, or
 * deletes another row of S1. Both directions. Each written S2 formula is
 * the editor's (or the starting point's), moved through both sides' changes,
 * worked out here by row arithmetic apart from the engine, and its value is
 * Excel's or marked.
 */
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { sameFormula } from '../../src/engine/xlsx/formula';
import { recalcModel } from '../../src/engine/xlsx/recalc';
import {
  cellKey,
  type CellModel,
  type Workbook,
  type WorkbookModel,
} from '../../src/engine/xlsx/types';
import { applyEdit } from './builders/edits';

const ROWS = 8;
const READERS = 6;

/** The starting point: S1's data, S2's formulas reading it, S3 apart. */
function baseOf(labels: { data: boolean; summary: boolean }): Workbook {
  const s1: Record<string, CellModel> = {};
  for (let r = 1; r <= ROWS; r++) {
    if (labels.data) s1[cellKey(r, 1)] = { r, c: 1, value: `item ${r}` };
    s1[cellKey(r, 2)] = { r, c: 2, value: 10 * r };
    s1[cellKey(r, 3)] = { r, c: 3, value: 100 * r };
  }
  const s2: Record<string, CellModel> = {};
  for (let i = 1; i <= READERS; i++) {
    if (labels.summary) s2[cellKey(i, 1)] = { r: i, c: 1, value: `line ${i}` };
    s2[cellKey(i, 2)] = { r: i, c: 2, formula: `S1!B${i + 1}*2`, value: 20 * (i + 1) };
  }
  return {
    sheets: [
      { name: 'S1', rowCount: ROWS, colCount: 3, cells: s1 },
      { name: 'S2', rowCount: READERS, colCount: 2, cells: s2 },
      { name: 'S3', rowCount: 1, colCount: 1, cells: { '1:1': { r: 1, c: 1, value: 1 } } },
    ],
    date1904: false,
    precisionAsDisplayed: false,
    tables: [],
  };
}

type Mover =
  | { kind: 'insert' | 'delete'; axis: 'row' | 'col'; at: number }
  | { kind: 'rename' }
  | { kind: 'addSheet' }
  | { kind: 'deleteSheet' };

type Editor =
  | { kind: 'nothing' }
  | { kind: 'edit'; line: number }
  | { kind: 'repoint'; line: number; to: number }
  | { kind: 'deleteRow'; at: number };

/**
 * The side's file with each sheet's name spelt bare in its formulas (S1!B5
 * where the engine writes 'S1'!B5, as S1 looks like a cell): the two read
 * alike, and a file may hold either.
 */
const bare = (model: Workbook): Workbook => ({
  ...model,
  sheets: model.sheets.map((sheet) => ({
    ...sheet,
    cells: Object.fromEntries(
      Object.entries(sheet.cells).map(([key, cell]) => [
        key,
        cell.formula ? { ...cell, formula: cell.formula.replaceAll(/'(S1|Data)'!/g, '$1!') } : cell,
      ]),
    ),
  })),
});

/** The version as Excel saves it: every formula's value computed. */
const saved = (model: WorkbookModel): Workbook =>
  recalcModel({ ...model, date1904: false, precisionAsDisplayed: false, tables: [] }, {}).model;

function withFormula(model: WorkbookModel, line: number, formula: string): WorkbookModel {
  return {
    ...model,
    sheets: model.sheets.map((sheet) =>
      sheet.name === 'S2'
        ? {
            ...sheet,
            cells: { ...sheet.cells, [cellKey(line, 2)]: { r: line, c: 2, formula, value: 0 } },
          }
        : sheet,
    ),
  };
}

function moved(base: Workbook, mover: Mover): Workbook {
  switch (mover.kind) {
    case 'rename':
      return saved({
        ...base,
        sheets: base.sheets.map((sheet) => ({
          ...sheet,
          name: sheet.name === 'S1' ? 'Data' : sheet.name,
          cells: Object.fromEntries(
            Object.entries(sheet.cells).map(([key, cell]) => [
              key,
              cell.formula ? { ...cell, formula: cell.formula.replaceAll('S1!', 'Data!') } : cell,
            ]),
          ),
        })),
      });
    case 'addSheet':
      return saved(applyEdit(base, { kind: 'addSheet' }));
    case 'deleteSheet':
      return saved(applyEdit(base, { kind: 'deleteSheet', sheet: 2 }));
    default:
      return saved(applyEdit(base, { ...mover, sheet: 0 }));
  }
}

function edited(base: Workbook, editor: Editor): Workbook {
  switch (editor.kind) {
    case 'nothing':
      return base;
    case 'edit':
      return saved(withFormula(base, editor.line, `S1!B${editor.line + 1}*3`));
    case 'repoint':
      return saved(withFormula(base, editor.line, `S1!B${editor.to}*2`));
    case 'deleteRow':
      return saved(applyEdit(base, { kind: 'delete', axis: 'row', sheet: 0, at: editor.at }));
  }
}

/**
 * `make`, run once for each argument list (the property draws the same
 * sides again and again; each costs a recalculation), its result frozen so
 * that no merge can change what a later case reads.
 */
function once<A extends unknown[], R>(make: (...args: A) => R): (...args: A) => R {
  const made = new Map<string, R>();
  return (...args) => {
    const key = JSON.stringify(args);
    if (!made.has(key)) made.set(key, frozen(make(...args)));
    return made.get(key) as R;
  };
}

function frozen<T>(value: T): T {
  if (value && typeof value === 'object' && !Object.isFrozen(value)) {
    Object.freeze(value);
    for (const inner of Object.values(value)) frozen(inner);
  }
  return value;
}

/** The starting point as Excel saves it, and each side's version of it, by labels. */
const savedBase = once((data: boolean, summary: boolean) => saved(baseOf({ data, summary })));
const movedBy = once((mover: Mover, data: boolean, summary: boolean) =>
  moved(savedBase(data, summary), mover),
);
const editedBy = once((editor: Editor, data: boolean, summary: boolean) =>
  edited(savedBase(data, summary), editor),
);

/** S2 line i's formula and value as Excel would hold them after both sides: by row arithmetic. */
function expected(
  i: number,
  mover: Mover,
  editor: Editor,
): { formula: string; value: number | null } {
  let row = i + 1;
  let times = 2;
  if (editor.kind === 'edit' && editor.line === i) times = 3;
  if (editor.kind === 'repoint' && editor.line === i) row = editor.to;
  const deleted = new Set<number>();
  if (mover.kind === 'delete' && mover.axis === 'row') deleted.add(mover.at);
  if (editor.kind === 'deleteRow') deleted.add(editor.at);
  if (deleted.has(row)) return { formula: `#REF!*${times}`, value: null };
  let now = row - [...deleted].filter((gone) => gone < row).length;
  if (mover.kind === 'insert' && mover.axis === 'row' && mover.at <= row) now++;
  let col = 2;
  if (mover.kind === 'insert' && mover.axis === 'col' && mover.at <= 2) col = 3;
  if (mover.kind === 'delete' && mover.axis === 'col') col = mover.at < 2 ? 1 : 2;
  const sheet = mover.kind === 'rename' ? 'Data' : 'S1';
  return {
    formula: `${sheet}!${String.fromCharCode(64 + col)}${now}*${times}`,
    value: 10 * row * times,
  };
}

const movers = fc.oneof(
  fc.record({
    kind: fc.constantFrom('insert' as const, 'delete' as const),
    axis: fc.constant('row' as const),
    at: fc.integer({ min: 1, max: ROWS }),
  }),
  fc.record({
    kind: fc.constant('insert' as const),
    axis: fc.constant('col' as const),
    at: fc.integer({ min: 1, max: 3 }),
  }),
  // deleting column B leaves nothing to read: a question, not a move
  fc.record({
    kind: fc.constant('delete' as const),
    axis: fc.constant('col' as const),
    at: fc.constantFrom(1, 3),
  }),
  fc.constant({ kind: 'rename' as const }),
  fc.constant({ kind: 'addSheet' as const }),
  fc.constant({ kind: 'deleteSheet' as const }),
);

const editors = fc.oneof(
  fc.constant({ kind: 'nothing' as const }),
  fc.record({ kind: fc.constant('edit' as const), line: fc.integer({ min: 1, max: READERS }) }),
  fc.record({
    kind: fc.constant('repoint' as const),
    line: fc.integer({ min: 1, max: READERS }),
    to: fc.integer({ min: 1, max: ROWS }),
  }),
  fc.record({ kind: fc.constant('deleteRow' as const), at: fc.integer({ min: 1, max: ROWS }) }),
);

/** Whether the editor's own formula reads a row the mover deleted: that one asks (#REF!). */
function editorReadsDeleted(mover: Mover, editor: Editor): boolean {
  if (mover.kind !== 'delete' || mover.axis !== 'row') return false;
  if (editor.kind === 'edit') return editor.line + 1 === mover.at;
  if (editor.kind === 'repoint') return editor.to === mover.at;
  return false;
}

describe('a merge where one side moves what another sheet reads and the other edits', () => {
  it('asks only where both changed a cell, and writes the editor’s formula moved', () => {
    fc.assert(
      fc.property(
        movers,
        editors,
        fc.boolean(),
        fc.boolean(),
        fc.boolean(),
        fc.boolean(),
        (mover, editor, moverIsMain, data, summary, spelt) => {
          const base = savedBase(data, summary);
          const spell = (model: Workbook) => (spelt ? bare(model) : model);
          const byMover = spell(movedBy(mover, data, summary));
          const byEditor = spell(editedBy(editor, data, summary));
          const [main, draft] = moverIsMain ? [byMover, byEditor] : [byEditor, byMover];
          const result = xlsxEngine.merge(base, main, draft, {});
          const asks = result.conflicts.map((conflict) => conflict.id);
          if (editorReadsDeleted(mover, editor)) {
            // the editor's formula reads a row the mover deleted: that formula is the question
            expect(asks.every((id) => id.startsWith('ref|'))).toBe(true);
            return;
          }
          expect(asks).toEqual([]);
          const s2 = result.model.sheets.find((sheet) => sheet.name === 'S2');
          for (let i = 1; i <= READERS; i++) {
            const want = expected(i, mover, editor);
            const cell = s2?.cells[cellKey(i, 2)];
            expect(
              sameFormula(cell?.formula ?? '', want.formula),
              `S2!B${i}: ${cell?.formula}, Excel ${want.formula}`,
            ).toBe(true);
            if (cell?.stale) continue;
            if (want.value === null) expect(cell?.value).toEqual({ error: '#REF!' });
            else expect(cell?.value, `S2!B${i}'s value`).toBe(want.value);
          }
        },
      ),
      { numRuns: 400 },
    );
  }, 300_000);

  // the reviewer's cases (q09 1, 2 and 6), with labels and without
  it.each([true, false])('the review’s three cases, labels %s', (labels) => {
    const base = savedBase(labels, labels);
    const cases: Array<[Mover, Editor, boolean]> = [
      [{ kind: 'delete', axis: 'row', at: 3 }, { kind: 'edit', line: 5 }, false],
      [{ kind: 'delete', axis: 'row', at: 3 }, { kind: 'edit', line: 5 }, true],
      [{ kind: 'delete', axis: 'row', at: 2 }, { kind: 'repoint', line: 6, to: 8 }, true],
    ];
    for (const [mover, editor, moverIsMain] of cases) {
      const [byMover, byEditor] = [
        bare(movedBy(mover, labels, labels)),
        bare(editedBy(editor, labels, labels)),
      ];
      const [main, draft] = moverIsMain ? [byMover, byEditor] : [byEditor, byMover];
      const result = xlsxEngine.merge(base, main, draft, {});
      expect(result.conflicts).toEqual([]);
      const line = editor.kind === 'nothing' || editor.kind === 'deleteRow' ? 1 : editor.line;
      const cell = result.model.sheets[1].cells[cellKey(line, 2)];
      expect(sameFormula(cell.formula ?? '', expected(line, mover, editor).formula)).toBe(true);
    }
  });
});
