/**
 * The costliest inputs found for recalculating and tracing formulas. The
 * limits on a file do not bound this work: a small file can hold formulas
 * that reference millions of cells. So the engine counts the work before
 * doing it (the formula budget, `src/engine/xlsx/formula.ts`) and beyond the
 * budget does neither, saying so. Each case here is a workbook just inside
 * the budget, shaped to make the most work of it, at full size.
 *
 * The budget's work is `emptyCells + references / REFERENCES_PER_UNIT`.
 * Per unit, references to ranges no two formulas share cost the most time
 * (each range its own edges in the calculation engine), so the recalculating
 * and tracing cases spend the budget on SUMPRODUCTs over distinct ranges; a
 * block of empty cells costs a little more memory and less time (see the
 * results). The checks cost per formula cell, so their cases fill the cell
 * and element limits instead, within the budget.
 *
 * A range many formulas read alike costs the calculation engine time only
 * (one vertex for it), so its count is `repeated / REPEATS_PER_UNIT`: the
 * shared-ranges cases are the ninth review's shape, a SUMIFS over two whole
 * columns on every row, at as many rows as the recalculation count lets in.
 * Tracing counts them in full, so a trace of it is beyond the budget.
 */
import { xlsxChecks } from '../../../src/engine/checks/xlsx-checks';
import { DEFAULT_LIMITS } from '../../../src/engine/common/limits';
import { cone, dependents, findInteractions } from '../../../src/engine/xlsx/deps';
import { diffWorkbooks, type WorkbookDiff } from '../../../src/engine/xlsx/diff';
import {
  FORMULA_WORK_BUDGET,
  formulaWork,
  REFERENCES_PER_UNIT,
} from '../../../src/engine/xlsx/formula';
import { mergeWorkbooks } from '../../../src/engine/xlsx/merge';
import { parseXlsx } from '../../../src/engine/xlsx/parse';
import { BUDGET_EVALUATIONS, recalcWork } from '../../../src/engine/xlsx/recalc';
import { traceOutputsDetailed } from '../../../src/engine/xlsx/trace';
import type { Pos, WorkbookModel } from '../../../src/engine/xlsx/types';
import { applyEditsDetailed, recalcXlsx } from '../../../src/engine/xlsx/write';
import { workbookParts, worksheet, zip } from '../files';
import { operationCase, type OperationCases } from './types';

const L = DEFAULT_LIMITS;

/** Rows each formula's two ranges span. */
const SPAN = 20_000;

/** Elements of a file outside its sheet's cells (parts, sheet list, relationships). */
const OVERHEAD_ELEMENTS = 1_000;

/** Key outputs: a total of every formula, and cells that read it. */
const OUTPUT_ROWS = [1, 2, 3, 4, 5, 6, 7];

/**
 * How many SUMPRODUCTs over distinct ranges fit the budget, with a little to
 * spare for the cells the calculation engine reads and the outputs. Checked
 * against both counts when the case is built.
 */
const FORMULAS = Math.floor((0.97 * FORMULA_WORK_BUDGET * REFERENCES_PER_UNIT) / (2 * SPAN));

/** How many times a merge evaluates a workbook (each of its files calibrated, then the result): it has that share of the budget. */
const MERGE_EVALUATIONS = 4;
const MERGE_SHARE = BUDGET_EVALUATIONS / MERGE_EVALUATIONS;

/** The merge cases' SUMPRODUCTs: the merge's share of the budget. */
const MERGE_FORMULAS = Math.floor(FORMULAS * MERGE_SHARE);

const sheetFile = (rows: string[]): Buffer =>
  zip(workbookParts([worksheet(`<sheetData>${rows.join('')}</sheetData>`)]));

/**
 * A sheet of SPAN + FORMULAS rows of two inputs (A, B); in column D, formula
 * i is SUMPRODUCT of rows i to i + SPAN - 1 of A and B; F1 totals them and
 * F2:F7 read F1. `bump` adds to every input of column A.
 */
function budgetFile(bump = 0, changedB2?: number, formulas = FORMULAS): Buffer {
  const rows: string[] = [];
  for (let r = 1; r <= SPAN + formulas; r++) {
    const b = r === 2 && changedB2 !== undefined ? changedB2 : r % 7;
    let cells = `<c r="A${r}"><v>${r + bump}</v></c><c r="B${r}"><v>${b}</v></c>`;
    if (r <= formulas)
      cells += `<c r="D${r}"><f>SUMPRODUCT(A${r}:A${r + SPAN - 1},B${r}:B${r + SPAN - 1})</f></c>`;
    if (r === 1) cells += `<c r="F1"><f>SUM(D1:D${formulas})</f></c>`;
    else if (OUTPUT_ROWS.includes(r)) cells += `<c r="F${r}"><f>F1*${r}</f></c>`;
    rows.push(`<row r="${r}">${cells}</row>`);
  }
  return sheetFile(rows);
}

/** Rows of the shared-ranges cases: just inside the recalculation count (checked when built), and the merge's share of it. */
const SHARED_ROWS = 3_950;
const MERGE_SHARED_ROWS = 2_790;

/**
 * SHARED_ROWS rows of a key (one of 50) in A and a number in B, and in C a
 * SUMIFS of B over the rows whose key is this row's, over whole columns;
 * `changedB50` sets B50.
 */
function sharedRangesFile(changedB50?: number, count = SHARED_ROWS): Buffer {
  const rows: string[] = [];
  // each key's total, as Excel would have stored it
  const totals = new Map<number, number>();
  for (let r = 1; r <= count; r++)
    totals.set(
      r % 50,
      (totals.get(r % 50) ?? 0) + (r === 50 && changedB50 !== undefined ? changedB50 : 1),
    );
  for (let r = 1; r <= count; r++) {
    const b = r === 50 && changedB50 !== undefined ? changedB50 : 1;
    rows.push(
      `<row r="${r}"><c r="A${r}" t="inlineStr"><is><t>k${r % 50}</t></is></c><c r="B${r}"><v>${b}</v></c><c r="C${r}"><f>SUMIFS($B:$B,$A:$A,A${r})</f><v>${totals.get(r % 50)}</v></c></row>`,
    );
  }
  return sheetFile(rows);
}

/** Throws unless recalculating a model spends nearly all the budget, or its `share` of it. */
function atRecalcBudget(model: WorkbookModel, share = 1): WorkbookModel {
  const budget = FORMULA_WORK_BUDGET * share;
  const work = recalcWork(model)?.work ?? Infinity;
  if (!(work <= budget && work > 0.9 * budget))
    throw new Error(
      `the case makes ${work} units of recalculation work, not just under the budget`,
    );
  return model;
}

/** Throws unless a model spends nearly all the budget, or its `share` of it, in the count recalculation uses and in tracing's. */
function atBudget(model: WorkbookModel, share = 1): WorkbookModel {
  const budget = FORMULA_WORK_BUDGET * share;
  const traced = formulaWork(model).work;
  const recalculated = recalcWork(model)?.work ?? Infinity;
  for (const work of [traced, recalculated])
    if (!(work <= budget && work > 0.9 * budget))
      throw new Error(`the case makes ${work} units of formula work, not just under the budget`);
  return model;
}

const inputs = (model: WorkbookModel): Pos[] =>
  Object.values(model.sheets[0].cells)
    .filter((cell) => !cell.formula && cell.c === 1)
    .map((cell) => ({ sheet: model.sheets[0].name, r: cell.r, c: cell.c }));

const outputs = (sheet: string): Pos[] => OUTPUT_ROWS.map((r) => ({ sheet, r, c: 6 }));

/** Rows a check case can have when each row costs `perRow` elements, within the element and cell limits. */
const checkRows = (perRow: number, cellsPerRow: number): number =>
  Math.min(
    Math.floor((L.elements - OVERHEAD_ELEMENTS) / perRow),
    Math.floor(L.cells / cellsPerRow),
  );

/** Two versions of a workbook for a check, their models and the diff between them. */
async function checkInput(
  base: Buffer,
  head: Buffer,
): Promise<{ base: WorkbookModel; head: WorkbookModel; diff: WorkbookDiff }> {
  const [b, h] = await Promise.all([parseXlsx(base), parseXlsx(head)]);
  return { base: b, head: h, diff: diffWorkbooks(b, h) };
}

function runCheck(
  key: string,
  input: { base: WorkbookModel; head: WorkbookModel; diff: WorkbookDiff },
): unknown {
  const check = xlsxChecks.find((candidate) => candidate.key === key);
  if (!check) throw new Error(`no check ${key}`);
  const outcome = check.run({ kind: 'xlsx', ...input });
  return { status: outcome.status, findings: outcome.findings.length };
}

/** Value and formula rows: A is a number, B a formula on it whose cached value is `cached`. */
function formulaRows(count: number, cached: (r: number) => string, typed = false): Buffer {
  const rows: string[] = [];
  for (let r = 1; r <= count; r++) {
    const b = typed ? `<c r="B${r}"><v>${2 * r}</v></c>` : `<c r="B${r}"${cached(r)}</c>`;
    rows.push(`<row r="${r}"><c r="A${r}"><v>${r}</v></c>${b}</row>`);
  }
  return sheetFile(rows);
}

/** Elements per row: the row, A's cell and value, B's cell, formula and value. */
const FORMULA_ROW_ELEMENTS = 6;
const FORMULA_ROWS = checkRows(FORMULA_ROW_ELEMENTS, 2);

/** Elements per row: the row, A's cell, inline string and text, B's cell, formula and value. */
const BALANCE_ROW_ELEMENTS = 7;
const BALANCE_ROWS = checkRows(BALANCE_ROW_ELEMENTS, 2);

const formulaRowsCase = (title: string) =>
  `${FORMULA_ROWS.toLocaleString('en-US')} rows of a number and a formula on it (the element limit), ${title}`;

export const CASES: OperationCases = {
  recalcXlsx: operationCase({
    operation: 'recalcXlsx',
    what: `${FORMULAS} SUMPRODUCTs, each over its own two ${SPAN.toLocaleString('en-US')}-row ranges, just inside the formula budget`,
    prepare: async () => {
      const file = budgetFile();
      atBudget(await parseXlsx(file));
      return file;
    },
    run: (file) => recalcXlsx(file),
  }),

  applyEdits: operationCase({
    operation: 'applyEdits',
    what: `one input typed into the recalcXlsx case's workbook, which is recalculated and written`,
    prepare: async () => {
      const file = budgetFile();
      atBudget(await parseXlsx(file));
      return file;
    },
    run: async (file) =>
      (await applyEditsDetailed(file, [{ kind: 'set', sheet: 'S1', addr: 'A1', input: '5' }]))
        .notices,
  }),

  'applyEdits-shared-ranges': operationCase({
    operation: 'applyEdits',
    what: `one input typed into ${SHARED_ROWS.toLocaleString('en-US')} rows each with a SUMIFS over two whole columns (the review's shape), just inside the recalculation count`,
    prepare: async () => {
      const file = sharedRangesFile();
      atRecalcBudget(await parseXlsx(file));
      return file;
    },
    run: async (file) =>
      (await applyEditsDetailed(file, [{ kind: 'set', sheet: 'S1', addr: 'B50', input: '2' }]))
        .notices,
  }),

  'merge-recalc-shared-ranges': operationCase({
    operation: 'three-way merge (recalculating)',
    what: `the applyEdits-shared-ranges shape at ${MERGE_SHARED_ROWS.toLocaleString('en-US')} rows, just inside a merge's share of the recalculation count (it evaluates the workbook four times), Main changing B50 and the draft B60, merged and recalculated`,
    prepare: async () => {
      const [base, main, branch] = await Promise.all(
        [
          sharedRangesFile(undefined, MERGE_SHARED_ROWS),
          sharedRangesFile(2, MERGE_SHARED_ROWS),
          sharedRangesFile(undefined, MERGE_SHARED_ROWS),
        ].map((file) => parseXlsx(file)),
      );
      atRecalcBudget(base, MERGE_SHARE);
      const cell = branch.sheets[0].cells['60:2'];
      if (cell) cell.value = 3;
      return { base, main, branch };
    },
    run: ({ base, main, branch }) => mergeWorkbooks(base, main, branch).notices,
  }),

  'merge-recalc': operationCase({
    operation: 'three-way merge (recalculating)',
    what: `the recalcXlsx case's shape at ${MERGE_FORMULAS} SUMPRODUCTs, just inside a merge's share of the budget (it evaluates the workbook four times), Main changing every input in column A and the draft one input in column B, merged and recalculated`,
    prepare: async () => {
      const [base, main, branch] = await Promise.all(
        [
          budgetFile(0, undefined, MERGE_FORMULAS),
          budgetFile(1, undefined, MERGE_FORMULAS),
          budgetFile(0, 99, MERGE_FORMULAS),
        ].map((file) => parseXlsx(file)),
      );
      atBudget(base, MERGE_SHARE);
      return { base, main, branch };
    },
    run: ({ base, main, branch }) => mergeWorkbooks(base, main, branch).notices,
  }),

  'merge-beyond-recalc-budget': operationCase({
    operation: 'three-way merge (not recalculating)',
    what: 'a small model and one SUM over two columns of empty cells whose area alone is beyond the formula budget; Main changes A1, the draft A2',
    prepare: async () => {
      const far = Math.ceil(FORMULA_WORK_BUDGET / 2) + 1;
      const file = (a1: number, a2: number): Buffer =>
        zip(
          workbookParts([
            worksheet(
              `<sheetData><row r="1"><c r="A1"><v>${a1}</v></c><c r="B1"><f>A1*10</f><v>0</v></c><c r="C1"><f>SUM(X1:Y${far})</f><v>0</v></c></row>` +
                `<row r="2"><c r="A2"><v>${a2}</v></c><c r="B2"><f>B1+A2</f><v>0</v></c></row>` +
                `<row r="${far}"><c r="Y${far}"><v>1</v></c></row></sheetData>`,
            ),
          ]),
        );
      const [base, main, branch] = await Promise.all(
        [file(1, 2), file(5, 2), file(1, 7)].map((buffer) => parseXlsx(buffer)),
      );
      return { base, main, branch };
    },
    run: ({ base, main, branch }) => mergeWorkbooks(base, main, branch).notices,
  }),

  dependents: operationCase({
    operation: 'dependents and cone',
    what: `the recalcXlsx case's workbook: every cell's dependents, then everything downstream of every input`,
    prepare: async () => atBudget(await parseXlsx(budgetFile())),
    run: (model) => cone(dependents(model), inputs(model)).size,
  }),

  traceOutputs: operationCase({
    operation: 'traceOutputs',
    what: `the recalcXlsx case's workbook with every input changed, tracing seven outputs that each depend on every formula`,
    prepare: async () => {
      const [before, after] = await Promise.all([
        parseXlsx(budgetFile()),
        parseXlsx(budgetFile(1)),
      ]);
      atBudget(before);
      const diff = diffWorkbooks(before, after);
      const traced = outputs(before.sheets[0].name).map((pos, i) => ({
        id: i + 1,
        before: pos,
        after: pos,
      }));
      return { before, after, diff, traced };
    },
    run: ({ before, after, diff, traced }) => {
      const result = traceOutputsDetailed(before, after, diff, traced);
      return { traced: result.drivers.size, notice: result.notice };
    },
  }),

  findInteractions: operationCase({
    operation: 'findInteractions',
    what: `the recalcXlsx case's workbook, Main changing every input and the draft the seven outputs`,
    prepare: async () => {
      const model = atBudget(await parseXlsx(budgetFile()));
      return { model, changed: { main: inputs(model), branch: outputs(model.sheets[0].name) } };
    },
    run: ({ model, changed }) => findInteractions(model, changed).length,
  }),

  'check-formula-errors': operationCase({
    operation: 'check xlsx.formula-errors',
    what: formulaRowsCase('every formula an error in the head and none in the base'),
    prepare: () =>
      checkInput(
        formulaRows(FORMULA_ROWS, (r) => `><f>A${r}*2</f><v>${2 * r}</v>`),
        formulaRows(FORMULA_ROWS, (r) => ` t="e"><f>A${r}/0</f><v>#DIV/0!</v>`),
      ),
    run: (input) => runCheck('xlsx.formula-errors', input),
  }),

  'check-hardcoded': operationCase({
    operation: 'check xlsx.hardcoded',
    what: formulaRowsCase('every formula typed over with a number in the head'),
    prepare: () =>
      checkInput(
        formulaRows(FORMULA_ROWS, (r) => `><f>A${r}*2</f><v>${2 * r}</v>`),
        formulaRows(FORMULA_ROWS, () => '', true),
      ),
    run: (input) => runCheck('xlsx.hardcoded', input),
  }),

  'check-balance': operationCase({
    operation: 'check xlsx.balance',
    what: `${BALANCE_ROWS.toLocaleString('en-US')} rows labelled as checks, each with a formula that is not zero (the element limit)`,
    prepare: () => {
      const rows: string[] = [];
      for (let r = 1; r <= BALANCE_ROWS; r++)
        rows.push(
          `<row r="${r}"><c r="A${r}" t="inlineStr"><is><t>Row ${r} check</t></is></c><c r="B${r}"><f>0.5-0.25</f><v>0.25</v></c></row>`,
        );
      const file = sheetFile(rows);
      return checkInput(file, file);
    },
    run: (input) => runCheck('xlsx.balance', input),
  }),
};
