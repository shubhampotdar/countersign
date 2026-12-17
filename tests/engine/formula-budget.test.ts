/**
 * The formula budget: one bound on the cells all the formulas of a workbook
 * reference together. Within it, the engine recalculates and traces; beyond
 * it, the file is still accepted, and each operation that would recalculate
 * or trace says in its result that it did not, rather than hanging or
 * answering as if it had looked.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxChecks } from '../../src/engine/checks/xlsx-checks';
import { colToLetters, MAX_COL, MAX_ROW, parseA1 } from '../../src/engine/xlsx/a1';
import { dependents, dependentsTraced, findInteractions } from '../../src/engine/xlsx/deps';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import {
  FORMULA_WORK_BUDGET,
  formulaWork,
  referenceRects,
  REFERENCES_PER_UNIT,
  TRACE_SKIPPED,
  traceNotice,
  tracesBeyondBudget,
} from '../../src/engine/xlsx/formula';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import {
  notRecalculatedNotice,
  RECALC_SKIPPED,
  RECALC_TOO_MUCH_TEXT,
  recalcModel as recalcWorkbook,
  recalcNotice,
  recalcWork,
  sheetGrid,
} from '../../src/engine/xlsx/recalc';
import { driversOf, editsOf, outputsFed, traceOutputs } from '../../src/engine/xlsx/trace';
import {
  cellKey,
  type CellModel,
  type SheetModel,
  type WorkbookModel,
} from '../../src/engine/xlsx/types';
import { applyEditsDetailed, recalcXlsx, recalcXlsxDetailed } from '../../src/engine/xlsx/write';
import { oneSheet, workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';
import { complete } from '../../src/engine/xlsx/types';
import { cpuMsSince, cpuStart } from './builders/cpu-time';

/** The recalculation, on a model built here completed as absent fields mean (types.ts `complete`). */
const recalcModel = (
  given: Parameters<typeof complete>[0],
  options?: Parameters<typeof recalcWorkbook>[1],
) => recalcWorkbook(complete(given), options);

/** Fast enough to mean "did not do the work"; doing it takes minutes or runs out of memory. */
const QUICKLY_MS = 3000;

type Cells = Record<string, number | string>;

/** A sheet of a model: values, and formulas written with a leading "=". */
function sheetOf(name: string, cells: Cells): SheetModel {
  const out: SheetModel = { name, rowCount: 0, colCount: 0, cells: {} };
  for (const [addr, content] of Object.entries(cells)) {
    const { r, c } = parseA1(addr);
    const cell: CellModel =
      typeof content === 'string' && content.startsWith('=')
        ? { r, c, formula: content.slice(1), value: 0 }
        : { r, c, value: content };
    out.cells[cellKey(r, c)] = cell;
    out.rowCount = Math.max(out.rowCount, r);
    out.colCount = Math.max(out.colCount, c);
  }
  return out;
}

const workbook = (...sheets: SheetModel[]): WorkbookModel => complete({ sheets });

/** A copy of a model, so one side of a merge can change without touching the others. */
const copy = (original: WorkbookModel): WorkbookModel => structuredClone(original);

/**
 * A range of empty cells whose area alone is beyond the budget: two columns,
 * this many rows, and a number at its far corner, so the data reaches it (a
 * range past the data is cut there, as a whole column is).
 */
const BEYOND_ROWS = Math.ceil(FORMULA_WORK_BUDGET / 2) + 1;
const BEYOND: Cells = { C1: `=SUM(X1:Y${BEYOND_ROWS})`, [`Y${BEYOND_ROWS}`]: 1 };

/** A small model with a key output fed by an input; `extra` cells are added to the sheet. */
function model(extra: Cells = {}): WorkbookModel {
  return workbook(sheetOf('S', { A1: 1, A2: 2, B1: '=A1*10', B2: '=B1+A2', ...extra }));
}

async function timed<T>(run: () => T | Promise<T>): Promise<{ value: T; ms: number }> {
  const started = cpuStart();
  const value = await run();
  return { value, ms: cpuMsSince(started) };
}

/** A one-sheet workbook file (sheet "S1"); cells are A1 references to numbers or "=formulas". */
function file(cells: Cells): Buffer {
  // each formula's value as Excel would have stored it; beyond the budget, 0
  const settled = recalcModel({ sheets: [sheetOf('S1', cells)] });
  const stored = (addr: string): number => {
    const { r, c } = parseA1(addr);
    const value = settled.notice ? 0 : settled.model.sheets[0].cells[cellKey(r, c)]?.value;
    return typeof value === 'number' ? value : 0;
  };
  const rows = new Map<number, string[]>();
  for (const [addr, content] of Object.entries(cells)) {
    const { r } = parseA1(addr);
    const xml =
      typeof content === 'string' && content.startsWith('=')
        ? `<c r="${addr}"><f>${content.slice(1).replace(/&/g, '&amp;').replace(/</g, '&lt;')}</f><v>${stored(addr)}</v></c>`
        : `<c r="${addr}"><v>${content}</v></c>`;
    rows.set(r, [...(rows.get(r) ?? []), xml]);
  }
  const sheetData = [...rows.entries()]
    .toSorted((x, y) => x[0] - y[0])
    .map(([r, xml]) => `<row r="${r}">${xml.join('')}</row>`)
    .join('');
  return buildZip(oneSheet(`<sheetData>${sheetData}</sheetData>`));
}

const valueOf = (m: WorkbookModel, addr: string, sheet = 0): unknown => {
  const { r, c } = parseA1(addr);
  return m.sheets[sheet].cells[cellKey(r, c)]?.value;
};

/** The rectangles a formula on sheet S references, as tuples. */
const rects = (formula: string) =>
  referenceRects(formula, 'S').map(({ sheet, r1, c1, r2, c2 }) => [sheet, r1, c1, r2, c2]);

describe('counting the cells formulas reference', () => {
  it('adds up the area of every reference of every formula, without expanding them', () => {
    const work = formulaWork(
      workbook(
        sheetOf('S', {
          A1: 1,
          B1: '=A1+A2',
          // 20 cells, twice: a cell two formulas reference counts for each
          C1: '=SUM(A1:B10)',
          B10: 2,
          C2: '=SUM($A$1:$B$10)',
        }),
      ),
    );
    expect(work.references).toBe(2 + 20 + 20);
  });

  it('reads a reversed range, and two references joined by a colon, as one range', () => {
    expect(rects('SUM(B10:A1)')).toEqual([['S', 1, 1, 10, 2]]);
    // spreadsheet engines read these as the range A1:B10 too
    expect(rects('SUM(A1 : B10)')).toEqual([['S', 1, 1, 10, 2]]);
    expect(rects("SUM(T!A1:T!B10)+'My T'!C3")).toEqual([
      ['T', 1, 1, 10, 2],
      ['My T', 3, 3, 3, 3],
    ]);
    // the range operator spans both ranges
    expect(rects('SUM(A1:B2:D4)')).toEqual([['S', 1, 1, 4, 4]]);
    // a reversed range as far as the sheet goes counts all of it
    const far = formulaWork(
      workbook(sheetOf('S', { A1: `=SUM(XFD1:A1000)`, [`${colToLetters(MAX_COL)}1000`]: 1 })),
    );
    expect(far.references).toBe(1000 * MAX_COL);
  });

  it('counts whole columns and rows at the used size of the sheet they name', () => {
    const work = formulaWork(
      workbook(
        // S is 50 rows by 3 columns; Data is 7 rows by 5 columns
        sheetOf('S', { C50: 1, A1: '=SUM(A:B)', B1: '=SUM(Data!C:C)', C1: '=SUM(2:3)' }),
        sheetOf('Data', { E7: 1 }),
      ),
    );
    expect(work.references).toBe(2 * 50 + 7 + 2 * 3);
  });

  it('cuts a range written out past the data where the data ends, as a whole column', () => {
    // past the used size of its sheet a range holds no formula and nothing an edit changed
    const work = formulaWork(workbook(sheetOf('S', { A1: '=SUM(B1:B1048576)', B5: 1 })));
    expect(work.references).toBe(5);
    expect(tracesBeyondBudget(workbook(sheetOf('S', { A1: '=SUM(B1:B1048576)' })))).toBe(false);
    // and recalculating it builds no more than the data: the sum is cut there too
    expect(recalcNotice(workbook(sheetOf('S', { A1: '=SUM(B1:B1048576)', B5: 1 })))).toBeNull();
  });

  it('counts the empty cells referenced once, at most the empty cells of the area references span', () => {
    const filled: Cells = {};
    for (let r = 1; r <= 10; r++) filled[`A${r}`] = r;
    const work = formulaWork(
      workbook(sheetOf('S', { ...filled, B1: '=SUM(A1:A1000)', B2: '=SUM(A1:A1000)', C1000: 1 })),
    );
    expect(work.references).toBe(2000);
    // the range holds 990 empty cells, whichever formula references them
    expect(work.emptyCells).toBe(990);
    expect(work.work).toBe(990 + 2000 / REFERENCES_PER_UNIT);
  });

  it('is within the budget up to its last unit', () => {
    const m = workbook(sheetOf('S', { A1: '=SUM(B1:B100)' }));
    const { work } = formulaWork(m);
    expect(tracesBeyondBudget(m, work)).toBe(false);
    expect(tracesBeyondBudget(m, work - 1)).toBe(true);
    expect(tracesBeyondBudget(model())).toBe(false);
    expect(tracesBeyondBudget(model(BEYOND))).toBe(true);
  });

  it('counts, for recalculation, what the calculation engine itself would build', () => {
    // OFFSET with fixed arguments is a range to HyperFormula, though no range is written
    const offset = workbook(sheetOf('S', { A1: `=SUM(OFFSET(C1,0,0,${BEYOND_ROWS},2))` }));
    expect(tracesBeyondBudget(offset)).toBe(false);
    expect(recalcWork(offset)?.work).toBeGreaterThan(FORMULA_WORK_BUDGET);
    expect(recalcNotice(offset)).toBe(RECALC_SKIPPED);
    // an array formula fills its whole output
    const array = workbook(sheetOf('S', { A1: `=SEQUENCE(${BEYOND_ROWS},2)` }));
    expect(recalcNotice(array)).toBe(RECALC_SKIPPED);
    expect(recalcNotice(model())).toBeNull();
  });
});

describe('beyond the budget, tracing is skipped and says so', () => {
  it('follows formulas within the budget', () => {
    const m = model({ C1: '=SUM(A:A)' });
    expect(traceNotice(m)).toBeNull();
    expect(dependents(m).get('s|1|1')).toEqual(['s|1|2', 's|1|3']);
    // a whole column is followed within the sheet's used rows
    expect(dependents(m).get('s|2|1')).toEqual(['s|2|2', 's|1|3']);
    const found = findInteractions(m, {
      main: [{ sheet: 'S', r: 1, c: 1 }],
      branch: [{ sheet: 'S', r: 2, c: 2 }],
    });
    expect(found.map((i) => [i.from.addr, i.to.addr])).toEqual([['A1', 'B2']]);
  });

  it('skips dependents, but finds interactions from the areas formulas read', () => {
    const big = model(BEYOND);
    expect(traceNotice(big)).toBe(TRACE_SKIPPED);
    expect(dependents(big).size).toBe(0);
    // never an empty map alone: the reason comes with it
    expect(dependentsTraced(big)).toEqual({ deps: new Map(), notice: TRACE_SKIPPED });
    expect(dependentsTraced(model({ C1: '=A1' })).notice).toBeUndefined();
    // interactions test changed cells against the areas read, expanding none: no budget stops them
    expect(
      findInteractions(big, {
        main: [{ sheet: 'S', r: 1, c: 1 }],
        branch: [{ sheet: 'S', r: 2, c: 2 }],
      }).map((i) => [i.from.addr, i.to.addr]),
    ).toEqual([['A1', 'B2']]);
    const main = copy(big);
    main.sheets[0].cells[cellKey(1, 1)].value = 5;
    const branch = copy(big);
    branch.sheets[0].cells[cellKey(2, 1)].value = 7;
    const merged = xlsxEngine.merge(big, main, branch, {});
    expect(merged.interactionsSkipped).toBeUndefined();
    // A1 and A2 each feed B2, but neither feeds the other
    expect(merged.interactions?.()).toEqual([]);
    // within the budget nothing is skipped, and "none found" is an empty list
    const small = model();
    const plain = xlsxEngine.merge(small, copy(small), copy(small), {});
    expect(plain.interactionsSkipped).toBeUndefined();
    expect(plain.interactions?.()).toEqual([]);
  });

  it('skips the drivers of a cell and the outputs an edit feeds', () => {
    const before = model(BEYOND);
    const after = copy(before);
    after.sheets[0].cells[cellKey(1, 1)].value = 5;
    const diff = diffWorkbooks(before, after);
    const edits = editsOf(before, after, diff);
    expect(edits.length).toBe(1);
    const at = { sheet: 'S', r: 2, c: 2 };
    expect(traceNotice(before, after)).toBe(TRACE_SKIPPED);
    expect(driversOf(before, after, edits, { after: at, before: at })).toEqual([]);
    expect(
      outputsFed(before, after, { after: [{ sheet: 'S', r: 1, c: 1 }] }, [
        { id: 1, label: 'Total', before: at, after: at },
      ]),
    ).toEqual([]);
    // an output missing from the map was not traced; one mapped to [] has no driver
    const traced = traceOutputs(before, after, diff, [{ id: 1, before: at, after: at }]);
    expect(traced.has(1)).toBe(false);
    // the same edit within the budget
    const small = model();
    const edited = copy(small);
    edited.sheets[0].cells[cellKey(1, 1)].value = 5;
    const smallDiff = diffWorkbooks(small, edited);
    const smallTrace = traceOutputs(small, edited, smallDiff, [{ id: 1, before: at, after: at }]);
    expect(smallTrace.get(1)?.map((driver) => driver.range)).toEqual(['A1']);
  });
});

describe('beyond the budget, recalculation is skipped and says so', () => {
  it('recalculates within the budget', () => {
    const result = recalcModel(model({ A1: 3 }));
    expect(result.notice).toBeUndefined();
    expect(valueOf(result.model, 'B2')).toBe(32);
  });

  it('keeps the cached values of a model beyond it, with a notice', async () => {
    const big = model({ A1: 3, ...BEYOND });
    const { value: result, ms } = await timed(() => recalcModel(big));
    expect(ms).toBeLessThan(QUICKLY_MS);
    expect(result.notice).toBe(RECALC_SKIPPED);
    expect(result.model).toBe(big);
    expect(result.changed).toBe(0);
    expect(valueOf(result.model, 'B2')).toBe(0);
  });

  // time: the bar's merge-beyond-recalc-budget (this input): it took a quarter of QUICKLY_MS alone
  it('merges without recalculating, and the merge and its file say so', async () => {
    const cells: Cells = { A1: 1, A2: 2, B1: '=A1*10', B2: '=B1+A2', ...BEYOND };
    const base = file(cells);
    const main = file({ ...cells, A1: 5 });
    const branch = file({ ...cells, A2: 7 });
    const [baseModel, mainModel, branchModel] = await Promise.all(
      [base, main, branch].map((buffer) => parseXlsx(buffer)),
    );
    const merged = mergeWorkbooks(baseModel, mainModel, branchModel);
    // and what the merge changed in Main's file (the draft's A2) reaches B2: kept, marked
    const marked = notRecalculatedNotice([{ sheet: 'S1', r: 2, c: 2 }]);
    expect(merged.notices).toEqual([RECALC_SKIPPED, marked]);
    const engineMerge = xlsxEngine.merge(baseModel, mainModel, branchModel, {});
    expect(engineMerge.notices).toEqual([RECALC_SKIPPED, marked]);
    const written = await engineMerge.write({ base, main, branch });
    expect(written.notices).toContain(RECALC_SKIPPED);
    // the merge is still checked, and checks out: it compares formulas, not their values
    expect(engineMerge.selfCheck(await parseXlsx(written.buffer)).ok).toBe(true);
    // the file asks Excel to recalculate when it opens
    const zip = await JSZip.loadAsync(written.buffer);
    expect(await zip.file('xl/workbook.xml')?.async('string')).toContain('fullCalcOnLoad="1"');
    // within the budget, no notice
    const small: Cells = { A1: 1, A2: 2, B1: '=A1*10', B2: '=B1+A2' };
    const plain = mergeWorkbooks(
      await parseXlsx(file(small)),
      await parseXlsx(file({ ...small, A1: 5 })),
      await parseXlsx(file({ ...small, A2: 7 })),
    );
    expect(plain.notices).toBeUndefined();
    expect(valueOf(plain.model, 'B2')).toBe(57);
  });

  it('applies edits without recalculating, and says so', async () => {
    const cells: Cells = { A1: 1, B1: '=A1*10', ...BEYOND };
    const out = await applyEditsDetailed(file(cells), [
      { kind: 'set', sheet: 'S1', addr: 'A1', input: '4' },
    ]);
    expect(out.notices).toContain(RECALC_SKIPPED);
    const edited = await parseXlsx(out.buffer);
    expect(valueOf(edited, 'A1')).toBe(4);
    // B1 keeps the value the file had: Excel recalculates it on opening
    expect(valueOf(edited, 'B1')).toBe(0);
    const rows = await applyEditsDetailed(file(cells), [
      { kind: 'insertRow', sheet: 'S1', row: 1 },
    ]);
    expect(rows.notices).toContain(RECALC_SKIPPED);
    const small = await applyEditsDetailed(file({ A1: 1, B1: '=A1*10' }), [
      { kind: 'set', sheet: 'S1', addr: 'A1', input: '4' },
    ]);
    expect(small.notices).not.toContain(RECALC_SKIPPED);
    expect(valueOf(await parseXlsx(small.buffer), 'B1')).toBe(40);
  });

  it('rewrites a file without recalculating it, and says so', async () => {
    const cells: Cells = { A1: 1, B1: '=A1*10', ...BEYOND };
    const { value: out, ms } = await timed(() => recalcXlsxDetailed(file(cells)));
    expect(ms).toBeLessThan(QUICKLY_MS);
    expect(out.recalculated).toBe(false);
    expect(out.notices).toEqual([RECALC_SKIPPED]);
    expect(valueOf(await parseXlsx(out.buffer), 'B1')).toBe(0);
    // the old call still returns the file
    expect(Buffer.isBuffer(await recalcXlsx(file(cells)))).toBe(true);
    const small = await recalcXlsxDetailed(file({ A1: 1, B1: '=A1*10' }));
    expect(small).toMatchObject({ recalculated: true, notices: [] });
    expect(valueOf(await parseXlsx(small.buffer), 'B1')).toBe(10);
  });

  it('refuses a range the calculation engine would reverse into most of a sheet, quickly', async () => {
    const { value: result, ms } = await timed(() =>
      recalcModel(workbook(sheetOf('S', { A1: '=SUM(XFD1:B1000)', A2: '=SUM(B1 : C900000)' }))),
    );
    expect(ms).toBeLessThan(QUICKLY_MS);
    expect(result.notice).toBe(RECALC_SKIPPED);
  });

  it('shows a text result longer than a cell can hold as #VALUE!, as Excel does', () => {
    const result = recalcModel(
      workbook(sheetOf('S', { A1: '=REPT("x",40000)', A2: '=REPT("x",3)' })),
    );
    expect(valueOf(result.model, 'A1')).toEqual({ error: '#VALUE!' });
    expect(valueOf(result.model, 'A2')).toBe('xxx');
  });
});

/** Runs one workbook check on two versions. */
function runCheck(key: string, base: WorkbookModel, head: WorkbookModel) {
  const check = xlsxChecks.find((candidate) => candidate.key === key);
  if (!check) throw new Error(`no check ${key}`);
  return check.run({ kind: 'xlsx', base, head, diff: diffWorkbooks(base, head) });
}

describe('checks that read recalculated values', () => {
  it('do not run on a workbook beyond the budget, and say why in one sentence', () => {
    const small = model({ A3: 'Balance check', B3: '=B1-B1' });
    const big = model({ A3: 'Balance check', B3: '=B1-B1', ...BEYOND });
    for (const key of ['xlsx.formula-errors', 'xlsx.balance']) {
      const outcome = runCheck(key, small, big);
      expect(outcome.status).toBe('not-run');
      expect(outcome.findings).toEqual([]);
      // one sentence, like every summary
      expect(outcome.summary).not.toMatch(/[.!?](\s|$)/);
      expect(outcome.summary).toMatch(/recalculates/);
      expect(runCheck(key, small, small).status).not.toBe('not-run');
    }
    // a new error is judged against the starting version's values too
    expect(runCheck('xlsx.formula-errors', big, small).status).toBe('not-run');
    expect(runCheck('xlsx.balance', big, small).status).not.toBe('not-run');
    // a formula typed over is seen in the formulas, not the values
    expect(runCheck('xlsx.hardcoded', big, big).status).toBe('passed');
  });
});

/** Text as long as a cell holds, nearly. */
const LONG_TEXT = 'x'.repeat(32_000);

/** More cells of LONG_TEXT, held or made, than the text budget (100 million characters) allows. */
const TEXT_BEYOND = 3200;

describe('text, which the count of references does not see', () => {
  it('stops text doubling from cell to cell at what a cell holds, as Excel does', async () => {
    const cells: Cells = { A1: 'xxxxxxxxxxxxxxxx' };
    // each cell twice the text of the one above, and in capitals beside it: 2^44 characters by row 41
    for (let r = 2; r <= 41; r++) {
      cells[`A${r}`] = `=A${r - 1}&A${r - 1}`;
      cells[`B${r}`] = `=UPPER(A${r})`;
    }
    const { value: result, ms } = await timed(() => recalcModel(workbook(sheetOf('S', cells))));
    expect(result.notice).toBeUndefined();
    // 16 × 2^10 characters fit; twice that is one more than a cell holds
    expect(valueOf(result.model, 'A11')).toBe('x'.repeat(16 * 2 ** 10));
    expect(valueOf(result.model, 'A12')).toEqual({ error: '#VALUE!' });
    expect(valueOf(result.model, 'B41')).toEqual({ error: '#VALUE!' });
    expect(ms).toBeLessThan(QUICKLY_MS);
  });

  it('shows text longer than JavaScript holds as #VALUE! too, rather than failing', () => {
    const result = recalcModel(workbook(sheetOf('S', { A1: '=LEN(REPT("ab",1000000000))' })));
    expect(result.notice).toBeUndefined();
    expect(valueOf(result.model, 'A1')).toEqual({ error: '#VALUE!' });
  });

  it('stops recalculating when the formulas make more text than the budget, and says so', async () => {
    const cells: Cells = { A1: LONG_TEXT };
    for (let r = 1; r <= TEXT_BEYOND; r++) cells[`B${r}`] = '=UPPER($A$1)';
    const original = workbook(sheetOf('S', cells));
    // the count cannot tell: the text is only known once made
    expect(recalcNotice(original)).toBeNull();
    const { value: result, ms } = await timed(() => recalcModel(original));
    expect(result.notice).toBe(RECALC_TOO_MUCH_TEXT);
    expect(result.model).toBe(original);
    expect(ms).toBeLessThan(QUICKLY_MS);
    // within the budget, the same formula is recalculated
    const fewer = recalcModel(workbook(sheetOf('S', { A1: LONG_TEXT, B1: '=UPPER($A$1)' })));
    expect(fewer.notice).toBeUndefined();
    expect(valueOf(fewer.model, 'B1')).toBe('X'.repeat(32_000));
  });

  it('counts the text cells hold, each cell for itself, and skips beyond the budget without reading it', async () => {
    const cells: Cells = { B1: '=1+1' };
    for (let r = 1; r <= TEXT_BEYOND; r++) cells[`A${r}`] = LONG_TEXT;
    const held = workbook(sheetOf('S', cells));
    expect(recalcNotice(held)).toBe(RECALC_TOO_MUCH_TEXT);
    const { value: result, ms } = await timed(() => recalcModel(held));
    expect(result).toEqual({ model: held, changed: 0, notice: RECALC_TOO_MUCH_TEXT });
    expect(ms).toBeLessThan(QUICKLY_MS);
    // and the checks that read values say why they did not run
    const outcome = runCheck('xlsx.formula-errors', held, held);
    expect(outcome.status).toBe('not-run');
    expect(outcome.summary).toMatch(/more text/);
  });
});

describe('the grid the calculation engine reads', () => {
  it('shares one empty row for every row without cells', () => {
    const sheet = sheetOf('S', { A1: '=A1048576+1', A1048576: 1 });
    const grid = sheetGrid(sheet, new Map(), false);
    expect(grid.length).toBe(MAX_ROW);
    // the first and last rows, and one array for all the others
    expect(new Set(grid).size).toBe(3);
  });

  it('recalculates a lone cell in the last row and column quickly', async () => {
    const last = `${colToLetters(MAX_COL)}${MAX_ROW}`;
    const m = workbook(sheetOf('S', { A1: `=${last}+1`, [last]: 1 }));
    const { value: result, ms } = await timed(() => recalcModel(m));
    expect(ms).toBeLessThan(QUICKLY_MS);
    expect(result.notice).toBeUndefined();
    expect(valueOf(result.model, 'A1')).toBe(2);
  });

  it('counts the width of every row it reads, and skips a sheet of far-right cells beyond the budget', async () => {
    const few: Cells = {};
    for (let r = 1; r <= 20; r++) {
      few[`A${r}`] = `=XFD${r}*2`;
      few[`XFD${r}`] = r;
    }
    const near = recalcModel(workbook(sheetOf('S', few)));
    expect(near.notice).toBeUndefined();
    expect(valueOf(near.model, 'A20')).toBe(40);
    // each row is read to its last cell: 16,384 positions a row
    const rows = Math.ceil((FORMULA_WORK_BUDGET * REFERENCES_PER_UNIT) / MAX_COL) + 1;
    const many: Cells = {};
    for (let r = 1; r <= rows; r++) many[`XFD${r}`] = r;
    many.A1 = '=XFD1*2';
    const { value: far, ms } = await timed(() => recalcModel(workbook(sheetOf('S', many))));
    expect(ms).toBeLessThan(QUICKLY_MS);
    expect(far.notice).toBe(RECALC_SKIPPED);
  });
});

describe('tracing in time proportional to what it follows', () => {
  it('finds interactions without following each changed cell through the whole workbook', async () => {
    // 6,000 inputs Main changed: all but the last summed and fed through a chain of
    // 6,000 formulas the draft left alone; the last feeds the one cell the draft changed
    const n = 6000;
    const cells: Cells = { B1: `=SUM(A1:A${n - 1})`, C1: `=A${n}*2` };
    for (let r = 1; r <= n; r++) cells[`A${r}`] = r;
    for (let r = 2; r <= n; r++) cells[`B${r}`] = `=B${r - 1}+1`;
    const m = workbook(sheetOf('S', cells));
    const changed = {
      main: Array.from({ length: n }, (_, i) => ({ sheet: 'S', r: i + 1, c: 1 })),
      branch: [{ sheet: 'S', r: 1, c: 3 }],
    };
    const { value: found, ms } = await timed(() => findInteractions(m, changed));
    expect(ms).toBeLessThan(QUICKLY_MS);
    expect(found.map((i) => [i.from.addr, i.to.addr])).toEqual([[`A${n}`, 'C1']]);
    // every changed input that feeds the changed cell is found, in Main's order
    const all = { ...changed, branch: [{ sheet: 'S', r: n, c: 2 }] };
    const many = findInteractions(m, all);
    expect(many.length).toBe(12);
    expect(many.slice(0, 2).map((i) => i.from.addr)).toEqual(['A1', 'A2']);
  });

  it('lists inserted rows as edits without reading the whole sheet for each', async () => {
    const before = workbook(sheetOf('S', { A1: 1 }));
    const cells: Cells = { A1: 1 };
    for (let r = 2; r <= 20_000; r++) cells[`A${r}`] = r;
    const after = workbook(sheetOf('S', cells));
    const diff = diffWorkbooks(before, after);
    const { value: edits, ms } = await timed(() => editsOf(before, after, diff));
    expect(ms).toBeLessThan(QUICKLY_MS);
    const inserted = edits.filter((edit) => edit.kind === 'rowsInserted');
    expect(inserted.length).toBe(19_999);
    expect(inserted[0].after).toEqual([{ sheet: 'S', r: 2, c: 1 }]);
  });
});

describe('a workbook file with a formula beyond the budget', () => {
  it('is still read', async () => {
    const parts = workbookParts([
      worksheet(
        `<sheetData><row r="1"><c r="A1"><f>${String(BEYOND.C1).slice(1)}</f></c></row><row r="${BEYOND_ROWS}"><c r="Y${BEYOND_ROWS}"><v>1</v></c></row></sheetData>`,
      ),
    ]);
    const parsed = await parseXlsx(buildZip(parts));
    expect(tracesBeyondBudget(parsed)).toBe(true);
  });
});
