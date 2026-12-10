/**
 * Whether HyperFormula's dependency graph sees all of what a function reads,
 * decided by test and not by hand (the ninth review, THE RULE part e).
 *
 * Generated over every function HyperFormula registers and every argument
 * position (the first four): the argument is a cell or a range of column B,
 * the others constants of their type (a range of column D where a range is
 * wanted). For each, a cell the argument names, one just inside its range's
 * far end, and ones just outside it (above, below, to the right) change:
 * their value, their kind (a constant becoming a formula of the same value,
 * a formula a constant, a formula another formula of the same value), to
 * empty, to text and to an error.
 *
 * Two answers are checked:
 * - the graph: a function is complete when the formula's value changed at
 *   least once and, every time it did, the graph reached it from the changed
 *   cell. GRAPH_COMPLETE (src/engine/xlsx/graph-trust.ts) must be exactly
 *   the complete ones; run with UPDATE_GRAPH_TRUST=1 to write it from this
 *   test's own output.
 * - the engine: the value an edit's recalculation writes (fed by the changed
 *   cell) equals a full recalculation's, or the formula is marked.
 */
import { writeFileSync } from 'node:fs';
import { HyperFormula } from 'hyperformula';
import { describe, expect, it } from 'vitest';
import { VOLATILE_FUNCTIONS } from '../../src/engine/xlsx/excel-functions';
import { GRAPH_COMPLETE } from '../../src/engine/xlsx/graph-trust';
import { graphFeeds, recalcModel } from '../../src/engine/xlsx/recalc';
import {
  cellKey,
  positionKey,
  type CellModel,
  type CellValue,
  type Pos,
  type SheetModel,
  type Workbook,
  type WorkbookModel,
} from '../../src/engine/xlsx/types';

interface Parameter {
  argumentType: string;
  optionalArg?: boolean;
  defaultValue?: unknown;
}

/** A function's parameters as HyperFormula declares them (through an alias too). */
function parametersOf(name: string): Parameter[] | undefined {
  const plugin = HyperFormula.getFunctionPlugin(name) as
    | {
        aliases?: Record<string, string>;
        implementedFunctions?: Record<string, { parameters?: Parameter[] }>;
      }
    | undefined;
  const own = plugin?.aliases?.[name] ?? name;
  return plugin?.implementedFunctions?.[own]?.parameters;
}

/** A constant for an argument of this type; a range of column D where a range is wanted. */
function constant(type: string): string {
  switch (type) {
    case 'RANGE':
      return 'D2:D4';
    case 'BOOLEAN':
      return 'TRUE';
    case 'STRING':
      return '"a"';
    case 'COMPLEX':
      return '"1+i"';
    default:
      return '2';
  }
}

const B = 2;
const C = 3;
const D = 4;
const FORMULA_AT = { r: 1, c: 6 };
/** column B's data (rows 1 to 6) and column D's */
const B_DATA = [2, 3, 5, 7, 11, 13];
const D_DATA = [1, 2, 3, 4, 5, 6];

/** What an argument names, and the cells that change around it: on it, just inside, just outside. */
const SHAPES = [
  {
    name: 'a cell',
    text: 'B2',
    targets: [
      { r: 2, c: B },
      { r: 3, c: B },
      { r: 1, c: B },
      { r: 2, c: C },
    ],
  },
  {
    name: 'a range',
    text: 'B2:B4',
    targets: [
      { r: 2, c: B },
      { r: 4, c: B },
      { r: 5, c: B },
      { r: 1, c: B },
      { r: 3, c: C },
    ],
  },
];

type Spec = { value: CellValue; formula?: string } | null;

/** A cell's change: what it holds before and after. */
const CHANGES: Array<{ name: string; before: Spec; after: Spec }> = [
  { name: 'its value', before: { value: 2 }, after: { value: 9 } },
  {
    name: 'a constant becoming a formula',
    before: { value: 2 },
    after: { value: 2, formula: '1+1' },
  },
  {
    name: 'a formula becoming a constant',
    before: { value: 2, formula: '1+1' },
    after: { value: 2 },
  },
  {
    name: 'a formula becoming another',
    before: { value: 2, formula: '1+1' },
    after: { value: 2, formula: '4-2' },
  },
  { name: 'emptied', before: { value: 2 }, after: null },
  { name: 'text', before: { value: 2 }, after: { value: 'a' } },
  { name: 'an error', before: { value: 2 }, after: { value: { error: '#N/A' } } },
  { name: 'another error', before: { value: 2 }, after: { value: { error: '#DIV/0!' } } },
  { name: 'a logical', before: { value: 2 }, after: { value: true } },
];

interface Case {
  fn: string;
  formula: string;
  sheet: string;
  target: Pos;
}

/**
 * Every case of one function: each argument position, each shape, each cell
 * around it. A function of no arguments is joined to a cell (PI()&B2): it
 * has no edge of its own to miss, and the graph must still see the cell.
 */
function casesOf(fn: string, parameters: Parameter[], first: number): Case[] {
  if (!parameters.length)
    return SHAPES[0].targets.map((target, i) => {
      const sheet = `T${first + i}`;
      return { fn, formula: `${fn}()&B2`, sheet, target: { sheet, ...target } };
    });
  const required = parameters.filter(
    (parameter) => !parameter.optionalArg && parameter.defaultValue === undefined,
  ).length;
  const cases: Case[] = [];
  for (let k = 0; k < Math.min(parameters.length, 4); k++)
    for (const shape of SHAPES) {
      const args = Array.from({ length: Math.max(required, k + 1) }, (_, i) =>
        i === k ? shape.text : constant(parameters[i]?.argumentType ?? 'ANY'),
      );
      for (const target of shape.targets) {
        const sheet = `T${first + cases.length}`;
        cases.push({
          fn,
          formula: `${fn}(${args.join(',')})`,
          sheet,
          target: { sheet, ...target },
        });
      }
    }
  return cases;
}

const cellOf = (r: number, c: number, spec: Spec): CellModel | undefined =>
  spec
    ? { r, c, value: spec.value, ...(spec.formula ? { formula: spec.formula } : {}) }
    : undefined;

/** The workbook holding every case, each on its own sheet, its changing cell as `spec`. */
function bookOf(cases: Case[], spec: (target: Pos) => Spec): Workbook {
  const sheets: SheetModel[] = cases.map((one) => {
    const cells: Record<string, CellModel> = {};
    for (const [i, value] of B_DATA.entries()) cells[cellKey(i + 1, B)] = { r: i + 1, c: B, value };
    for (const [i, value] of D_DATA.entries()) cells[cellKey(i + 1, D)] = { r: i + 1, c: D, value };
    const key = cellKey(one.target.r, one.target.c);
    const changed = cellOf(one.target.r, one.target.c, spec(one.target));
    if (changed) cells[key] = changed;
    else delete cells[key];
    cells[cellKey(FORMULA_AT.r, FORMULA_AT.c)] = {
      r: FORMULA_AT.r,
      c: FORMULA_AT.c,
      formula: one.formula,
      value: null,
    };
    return { name: one.sheet, rowCount: 6, colCount: 6, cells };
  });
  return { sheets, date1904: false, precisionAsDisplayed: false, tables: [] };
}

const valueAt = (model: WorkbookModel, sheet: string): CellValue | undefined =>
  model.sheets.find((one) => one.name === sheet)?.cells[cellKey(FORMULA_AT.r, FORMULA_AT.c)]?.value;

const same = (a: CellValue | undefined, b: CellValue | undefined): boolean =>
  JSON.stringify(a) === JSON.stringify(b);

/** With the changed cells as `spec` in the version `model` (values as computed). */
function changedTo(model: Workbook, cases: Case[], spec: Spec): Workbook {
  const bySheet = new Map(cases.map((one) => [one.sheet, one.target]));
  return {
    ...model,
    sheets: model.sheets.map((sheet) => {
      const target = bySheet.get(sheet.name);
      if (!target) return sheet;
      const cells = { ...sheet.cells };
      const key = cellKey(target.r, target.c);
      const cell = cellOf(target.r, target.c, spec);
      if (cell) cells[key] = cell;
      else delete cells[key];
      return { ...sheet, cells };
    }),
  };
}

interface Finding {
  /** the formula's value changed and the graph reached it */
  reached: number;
  /** the formula's value changed and the graph did not reach it: what changed, and how */
  missed: string[];
  /** an edit wrote a value other than a full recalculation's, unmarked */
  wrong: string[];
}

/** Runs every change over the cases of a batch of functions. */
function runBatch(cases: Case[], findings: Map<string, Finding>): void {
  for (const change of CHANGES) {
    const before = recalcModel(
      bookOf(cases, () => change.before),
      {},
    ).model;
    const after = changedTo(before, cases, change.after);
    const full = recalcModel(after, {}).model;
    const starts = cases.map((one) => one.target);
    const graph = graphFeeds(after, starts);
    const edit = recalcModel(after, { changed: starts });
    const marked = new Set((edit.stale ?? []).map((pos) => positionKey(pos.sheet, pos.r, pos.c)));
    for (const one of cases) {
      const finding = findings.get(one.fn) ?? { reached: 0, missed: [], wrong: [] };
      findings.set(one.fn, finding);
      const key = positionKey(one.sheet, FORMULA_AT.r, FORMULA_AT.c);
      const label = `${one.formula}, ${String.fromCharCode(64 + one.target.c)}${one.target.r} ${change.name}`;
      const [was, is] = [valueAt(before, one.sheet), valueAt(full, one.sheet)];
      if (!same(was, is)) {
        if (graph.has(key)) finding.reached++;
        else finding.missed.push(label);
      }
      // a volatile function's value is of the moment it is computed: two never agree
      if (VOLATILE_FUNCTIONS.has(one.fn)) continue;
      if (!marked.has(key) && !same(valueAt(edit.model, one.sheet), is))
        finding.wrong.push(
          `${label}: wrote ${JSON.stringify(valueAt(edit.model, one.sheet))}, full ${JSON.stringify(is)}`,
        );
    }
  }
}

const FILE = new URL('../../src/engine/xlsx/graph-trust.ts', import.meta.url);

/** Names written one to a line, as a list's items. */
const lines = (names: string[]) => names.map((name) => `  '${name}',\n`).join('');

/** graph-trust.ts as this test writes it. */
function trustFile(complete: string[], findings: Map<string, Finding>): string {
  const incomplete = [...findings]
    .filter(([fn, finding]) => finding.missed.length && !VOLATILE_FUNCTIONS.has(fn))
    .map(([fn, finding]) => `${fn}: ${finding.missed[0]}`);
  return `/**
 * Written by tests/engine/graph-trust.test.ts (UPDATE_GRAPH_TRUST=1), not by
 * hand. The functions for which a generated test showed HyperFormula's
 * dependency graph complete: over every argument position, a change of the
 * value or the kind of a cell the argument names, or of one just inside or
 * just outside its range, reached the formula through the graph whenever the
 * formula's value changed. The graph is asked what a change feeds only for
 * formulas made wholly of these; the reader follows every other (reads.ts).
 * A volatile function (NOW, RAND…) is never among them: its value moves with
 * the clock or by chance, so whether a change reached it cannot be told.
 */
export const GRAPH_COMPLETE: ReadonlySet<string> = new Set([
${lines(complete)}]);

/**
 * The functions the test found the graph misses an edge for, each with the
 * first change it missed (for the record: none of them is in GRAPH_COMPLETE).
 */
export const GRAPH_INCOMPLETE: readonly string[] = [
${lines(incomplete.map((line) => line.replaceAll('\\', '\\\\').replaceAll("'", "\\'")))}];
`;
}

describe('HyperFormula’s graph is trusted only where a test shows it complete', () => {
  const functions = HyperFormula.getRegisteredFunctionNames('enGB').toSorted();
  const findings = new Map<string, Finding>();

  it('runs every function, argument position, shape and change', { timeout: 600_000 }, () => {
    let batch: Case[] = [];
    let next = 0;
    for (const fn of functions) {
      const parameters = parametersOf(fn);
      if (!parameters) continue;
      const cases = casesOf(fn, parameters, next);
      next += cases.length;
      batch.push(...cases);
      if (batch.length < 400) continue;
      runBatch(batch, findings);
      batch = [];
    }
    if (batch.length) runBatch(batch, findings);
    expect(findings.size).toBeGreaterThan(300);
  });

  it('the list of functions the graph is trusted for is the test’s own', () => {
    const complete = [...findings]
      // a volatile function's value moves by itself, so its finding is of the moment: never trusted
      .filter(
        ([fn, finding]) =>
          !VOLATILE_FUNCTIONS.has(fn) && finding.reached > 0 && finding.missed.length === 0,
      )
      .map(([fn]) => fn)
      .toSorted();
    if (process.env.UPDATE_GRAPH_TRUST) writeFileSync(FILE, trustFile(complete, findings));
    expect([...GRAPH_COMPLETE].toSorted()).toEqual(complete);
  });

  it('an edit writes what a full recalculation does, or marks the formula', () => {
    const wrong = [...findings.values()].flatMap((finding) => finding.wrong);
    expect(wrong).toEqual([]);
  });
});
