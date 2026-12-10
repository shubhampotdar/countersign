/**
 * What the ninth review did not reach, each covered here (the docx list is in
 * docx-list-places.test.ts, the column variant of the cross-sheet merges in
 * cross-sheet-columns.test.ts):
 *
 *  - a sheet added or deleted by one side, against the other side's edits;
 *  - a formula reading another workbook ([1]S1!B2): the other side's rows of
 *    this workbook's S1 never move it, and it is never computed from them;
 *  - a 3-D range (S1:S3!B2) read by SUM and by INDEX: recalculated right or
 *    marked, never a wrong value unmarked;
 *  - a merge of a workbook that iterates its circular references: the cycle
 *    and what it feeds marked, nothing else, and the setting kept.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { sameFormula } from '../../src/engine/xlsx/formula';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { recalcModel } from '../../src/engine/xlsx/recalc';
import {
  cellKey,
  type CellModel,
  type Workbook,
  type WorkbookModel,
} from '../../src/engine/xlsx/types';
import { applyEdit } from './builders/edits';
import { oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

function cell(r: number, c: number, value: CellModel['value'], formula?: string): CellModel {
  return formula ? { r, c, value, formula } : { r, c, value };
}

/** Sheets by name, each a map of A1 addresses to a value or `=formula`. */
function workbook(sheets: Record<string, Record<string, number | string>>): Workbook {
  return {
    sheets: Object.entries(sheets).map(([name, cells]) => {
      const out: Record<string, CellModel> = {};
      let rows = 0;
      let cols = 0;
      for (const [a1, given] of Object.entries(cells)) {
        const match = /^([A-Z])(\d+)$/.exec(a1);
        if (!match) throw new Error(a1);
        const r = Number(match[2]);
        const c = match[1].charCodeAt(0) - 64;
        out[cellKey(r, c)] =
          typeof given === 'string' && given.startsWith('=')
            ? cell(r, c, 0, given.slice(1))
            : cell(r, c, given);
        rows = Math.max(rows, r);
        cols = Math.max(cols, c);
      }
      return { name, rowCount: rows, colCount: cols, cells: out };
    }),
    date1904: false,
    precisionAsDisplayed: false,
    tables: [],
  };
}

/** The version as Excel saves it: every formula's value computed. */
const saved = (model: WorkbookModel): Workbook => recalcModel(complete(model), {}).model;

/** A model with every field a Workbook has. */
const complete = (model: WorkbookModel): Workbook => ({
  ...model,
  date1904: false,
  precisionAsDisplayed: false,
  tables: model.tables ?? [],
});

const formulaAt = (model: WorkbookModel, sheet: string, r: number, c: number) =>
  model.sheets.find((one) => one.name === sheet)?.cells[cellKey(r, c)]?.formula;

const DATA = { A1: 'a', B1: 10, A2: 'b', B2: 20, A3: 'c', B3: 30, A4: 'd', B4: 40 };

describe('a sheet added or deleted by one side', () => {
  const base = saved(workbook({ S1: DATA, S2: { A1: 'x', B1: '=S1!B2*2' }, S3: { A1: 5 } }));

  it.each(['main', 'branch'] as const)(
    'a sheet %s adds reads S1, the other inserts a row in S1: its formula moved',
    (adder) => {
      const adding = saved({
        ...base,
        sheets: [...base.sheets, workbook({ New: { A1: '=S1!B3+1' } }).sheets[0]],
      });
      const inserting = saved(applyEdit(base, { kind: 'insert', axis: 'row', sheet: 0, at: 1 }));
      const [main, branch] = adder === 'main' ? [adding, inserting] : [inserting, adding];
      const result = mergeWorkbooks(base, main, branch);
      expect(result.conflicts).toEqual([]);
      expect(sameFormula(formulaAt(result.model, 'New', 1, 1) ?? '', 'S1!B4+1')).toBe(true);
      expect(sameFormula(formulaAt(result.model, 'S2', 1, 2) ?? '', 'S1!B3*2')).toBe(true);
    },
  );

  it.each(['main', 'branch'] as const)(
    '%s deletes S3, the other adds a formula reading it: a conflict on that formula',
    (deleter) => {
      const deleting = saved(applyEdit(base, { kind: 'deleteSheet', sheet: 2 }));
      const reading = saved(
        workbook({ S1: DATA, S2: { A1: 'x', B1: '=S1!B2*2', B2: '=S3!A1*2' }, S3: { A1: 5 } }),
      );
      const [main, branch] = deleter === 'main' ? [deleting, reading] : [reading, deleting];
      const result = mergeWorkbooks(base, main, branch);
      const user = deleter === 'main' ? 'branch' : 'main';
      expect(result.conflicts.map((one) => one.id)).toEqual([`ref|${user}|S2|2|2`]);
      expect(result.model.sheets.map((sheet) => sheet.name)).toEqual(['S1', 'S2']);
    },
  );

  it.each(['main', 'branch'] as const)(
    '%s deletes S3, the other edits a cell on it: the sheet-delete-edit question',
    (deleter) => {
      const deleting = saved(applyEdit(base, { kind: 'deleteSheet', sheet: 2 }));
      const editing = saved(workbook({ S1: DATA, S2: { A1: 'x', B1: '=S1!B2*2' }, S3: { A1: 6 } }));
      const [main, branch] = deleter === 'main' ? [deleting, editing] : [editing, deleting];
      const result = mergeWorkbooks(base, main, branch);
      expect(result.conflicts.map((one) => one.kind)).toEqual(['sheet-delete-edit']);
    },
  );

  it('both add a sheet of one name with different cells: the sheet-add-add question', () => {
    const add = (value: number) =>
      saved({ ...base, sheets: [...base.sheets, workbook({ New: { A1: value } }).sheets[0]] });
    const result = mergeWorkbooks(base, add(1), add(2));
    expect(result.conflicts.map((one) => one.kind)).toEqual(['sheet-add-add']);
  });

  it('one side deletes S3, the other edits S1: both, without a question', () => {
    const deleting = saved(applyEdit(base, { kind: 'deleteSheet', sheet: 2 }));
    const editing = saved(applyEdit(base, { kind: 'value', sheet: 0, r: 2, c: 2, value: 25 }));
    const result = mergeWorkbooks(base, deleting, editing);
    expect(result.conflicts).toEqual([]);
    expect(result.model.sheets.map((sheet) => sheet.name)).toEqual(['S1', 'S2']);
    expect(result.model.sheets[1].cells[cellKey(1, 2)]?.value).toBe(50);
  });
});

describe('a formula reading another workbook', () => {
  // [1]S1!B2 is S1 of the first linked workbook; this one has an S1 too
  const base = workbook({
    S1: DATA,
    S2: { A1: 'x', B1: '=[1]S1!B2*2', B2: '=S1!B2*2' },
  });
  base.sheets[1].cells[cellKey(1, 2)].value = 999;
  base.sheets[1].cells[cellKey(2, 2)].value = 40;

  it.each(['main', 'branch'] as const)(
    '%s inserts a row in this S1, the other edits the linked formula: only this S1’s references move',
    (inserter) => {
      const inserting = applyEdit(base, { kind: 'insert', axis: 'row', sheet: 0, at: 1 });
      const editing = workbook({ S1: DATA, S2: { A1: 'x', B1: '=[1]S1!B3*2', B2: '=S1!B2*2' } });
      editing.sheets[1].cells[cellKey(1, 2)].value = 777;
      editing.sheets[1].cells[cellKey(2, 2)].value = 40;
      const [main, branch] = inserter === 'main' ? [inserting, editing] : [editing, inserting];
      const result = mergeWorkbooks(base, main, branch);
      expect(result.conflicts).toEqual([]);
      expect(formulaAt(result.model, 'S2', 1, 2)).toBe('[1]S1!B3*2');
      expect(sameFormula(formulaAt(result.model, 'S2', 2, 2) ?? '', 'S1!B3*2')).toBe(true);
    },
  );

  it('an edit to this S1 never computes the linked formula from it', () => {
    const edited = applyEdit(base, { kind: 'value', sheet: 0, r: 2, c: 2, value: 21 });
    const result = recalcModel(complete(edited), { changed: [{ sheet: 'S1', r: 2, c: 2 }] });
    const linked = result.model.sheets[1].cells[cellKey(1, 2)];
    // Excel's value of the other workbook stays; this S1's B2 (21) is not what it reads
    expect(linked.value).toBe(999);
    expect(result.model.sheets[1].cells[cellKey(2, 2)].value).toBe(42);
  });
});

describe('a 3-D range', () => {
  const base = saved(
    workbook({
      S1: { B2: 1, B3: 10 },
      S2: { B2: 2, B3: 20 },
      S3: { B2: 3, B3: 30 },
      T: { A1: '=SUM(S1:S3!B2)', A2: '=INDEX(S1:S3!B2:B3,2)', A3: '=S2!B2*5' },
    }),
  );
  // the values Excel stores for them
  base.sheets[3].cells[cellKey(1, 1)].value = 6;
  base.sheets[3].cells[cellKey(2, 1)].value = { error: '#VALUE!' };

  it('an edit to a sheet inside it: recalculated right or marked, never wrong', () => {
    const edited = applyEdit(base, { kind: 'value', sheet: 1, r: 2, c: 2, value: 7 });
    const result = recalcModel(complete(edited), { changed: [{ sheet: 'S2', r: 2, c: 2 }] });
    const t = result.model.sheets[3].cells;
    const stale = new Set((result.stale ?? []).map((pos) => `${pos.sheet}|${pos.r}|${pos.c}`));
    // SUM over the three sheets: 1 + 7 + 3
    if (!stale.has('T|1|1')) expect(t[cellKey(1, 1)].value).toBe(11);
    // INDEX of a 3-D range is #VALUE! in Excel
    if (!stale.has('T|2|1')) expect(t[cellKey(2, 1)].value).toEqual({ error: '#VALUE!' });
    expect(t[cellKey(3, 1)].value).toBe(35);
  });

  it('a merge: Main edits S2!B2, the draft S3!B2, both read by the SUM: recalculated right or marked', () => {
    // each side as Excel saves it: its own SUM over the three sheets
    const main = applyEdit(base, { kind: 'value', sheet: 1, r: 2, c: 2, value: 7 });
    main.sheets[3].cells[cellKey(1, 1)].value = 11;
    main.sheets[3].cells[cellKey(3, 1)].value = 35;
    const branch = applyEdit(base, { kind: 'value', sheet: 2, r: 2, c: 2, value: 4 });
    branch.sheets[3].cells[cellKey(1, 1)].value = 7;
    const result = mergeWorkbooks(base, main, branch);
    expect(result.conflicts).toEqual([]);
    const t = result.model.sheets[3].cells;
    // 1 + 7 + 4
    if (!t[cellKey(1, 1)].stale) expect(t[cellKey(1, 1)].value).toBe(12);
    if (!t[cellKey(2, 1)].stale) expect(t[cellKey(2, 1)].value).toEqual({ error: '#VALUE!' });
    expect(t[cellKey(3, 1)].value).toBe(35);
  });
});

describe('a merge of a workbook that iterates its circular references', () => {
  const ITERATE =
    '<calcPr calcId="191029" iterate="1" iterateCount="100" iterateDelta="0.000001"/>';
  /** B1 = A1 + 0.1*C1, C1 = 0.5*B1, D1 = B1*2 (Excel iterates to B1 = A1/0.95); E1 = A2*3 apart. */
  const file = (a1: number, a2: number) =>
    buildZip(
      oneSheet(
        `<sheetData><row r="1"><c r="A1"><v>${a1}</v></c>` +
          `<c r="B1"><f>A1+0.1*C1</f><v>${a1 / 0.95}</v></c>` +
          `<c r="C1"><f>0.5*B1</f><v>${a1 / 1.9}</v></c>` +
          `<c r="D1"><f>B1*2</f><v>${(2 * a1) / 0.95}</v></c>` +
          `<c r="E1"><f>A2*3</f><v>${a2 * 3}</v></c></row>` +
          `<row r="2"><c r="A2"><v>${a2}</v></c></row></sheetData>`,
        ITERATE,
      ),
    );

  it('Main changes what feeds the cycle, the draft what feeds E1: the cycle marked, E1 computed, the setting kept', async () => {
    const base = file(100, 1);
    const main = file(200, 1);
    const draft = file(100, 4);
    const [b, m, d] = await Promise.all([base, main, draft].map((one) => parseXlsx(one)));
    const result = xlsxEngine.merge(b, m, d, {});
    expect(result.conflicts).toEqual([]);
    const written = await result.write({ base, main, branch: draft });
    const merged = await parseXlsx(written.buffer);
    const cells = merged.sheets[0].cells;
    expect(cells[cellKey(1, 1)].value).toBe(200);
    expect(cells[cellKey(1, 5)].value).toBe(12);
    // Main's values of the cycle are Excel's for A1 = 200: kept as they are
    expect(cells[cellKey(1, 2)].value).toBeCloseTo(200 / 0.95, 6);
    expect(JSON.stringify(cells)).not.toContain('CYCLE');
    expect(written.notRecalculated ?? []).not.toContain("'S1'!E1");
    expect(written.buffer.toString('latin1')).not.toContain('CYCLE');
    expect(result.selfCheck(merged).ok).toBe(true);
  });

  it('the draft changes what feeds the cycle: the cycle and what it feeds marked, Excel recalculates', async () => {
    const base = file(100, 1);
    const main = file(100, 2);
    const draft = file(300, 1);
    const [b, m, d] = await Promise.all([base, main, draft].map((one) => parseXlsx(one)));
    const result = xlsxEngine.merge(b, m, d, {});
    const written = await result.write({ base, main, branch: draft });
    const marked = written.notRecalculated ?? [];
    for (const address of ["'S1'!B1", "'S1'!C1", "'S1'!D1"]) expect(marked).toContain(address);
    expect(marked).not.toContain("'S1'!E1");
    const merged = await parseXlsx(written.buffer);
    expect(merged.sheets[0].cells[cellKey(1, 5)].value).toBe(6);
    expect(result.selfCheck(merged).ok).toBe(true);
  });
});
