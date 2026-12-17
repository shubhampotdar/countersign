/**
 * Shared and array formulas, and the formulas of conditional formats and
 * validations, against "did this side change this cell" (the tenth review,
 * not reached). A value a formula recalculated because its input changed is
 * not a change of that cell: Main typing an input and the draft rewriting the
 * shared formula beside it, or the array over it, both arrive with no
 * conflict. Only the same thing changed differently on both sides is one.
 *
 * Generated: inputs in A2:A6, a shared formula A*2 in B2:B6, a legacy array
 * {=A2:A3*m} in C2:C3, a conditional format over A2:A6 (A2>$K$1+o) and a
 * validation (whole number up to $K$2+e); each side changes a few of them:
 * every target of one side against every target of the other.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

interface State {
  inputs: number[];
  /** shared children rewritten (rows 3..6): the multiplier their own formula uses */
  children: Record<number, number>;
  arrayTimes: number;
  cfOffset: number;
  dvExtra: number;
  k1: number;
}

const BASE: State = {
  inputs: [4, 7, 2, 9, 5],
  children: {},
  arrayTimes: 10,
  cfOffset: 0,
  dvExtra: 0,
  k1: 5,
};

type Change =
  | { target: `A${number}`; value: number }
  | { target: `B${number}`; times: number }
  | { target: 'array'; times: number }
  | { target: 'cf'; offset: number }
  | { target: 'dv'; extra: number }
  | { target: 'K1'; value: number };

/** Each target, and the values a side may give it (the starting point's among the inputs': A4 is 2). */
const TARGETS = ['A2', 'A3', 'A4', 'A5', 'A6', 'B3', 'B4', 'B5', 'B6', 'array', 'cf', 'dv', 'K1'];

/** A change of `target` to the `n`th of its values, counted round. */
function changeOf(target: string, n: number): Change {
  const pick = (values: number[]) => values[n % values.length];
  if (target === 'array') return { target, times: pick([20, 30]) };
  if (target === 'cf') return { target, offset: pick([1, 2]) };
  if (target === 'dv') return { target, extra: pick([5, 6]) };
  if (target === 'K1') return { target, value: pick([6, 8]) };
  if (target.startsWith('A')) return { target: target as `A${number}`, value: pick([1, 2, 3]) };
  return { target: target as `B${number}`, times: pick([3, 4]) };
}

/**
 * The targets in four groups a side changes together, one change per target;
 * never every cell of one row (its input and its own formula), which the row
 * alignment takes for the row replaced (reported with the tenth review: a
 * row-delete-edit conflict whose "keep" doubles the row; not this test's
 * subject).
 */
const GROUPS = [
  ['A2', 'A3', 'B4', 'cf'],
  ['A4', 'A5', 'B6', 'dv'],
  ['A6', 'B3', 'array'],
  ['B5', 'K1'],
];

/** Group `g`'s changes, the values taken from the `variant`th on. */
const side = (g: number, variant: number): Change[] =>
  GROUPS[g].map((target, i) => changeOf(target, variant + i));

/**
 * Neither side changing; each group on one side alone; and every group of
 * Main's against every group of the draft's. A group against itself twice:
 * the same changes on both sides, and each target changed differently (the
 * draft setting A4 back to 2); against another, the draft's values taken
 * from the first or the second in turn.
 */
const CASES: Array<[Change[], Change[]]> = [
  [[], []],
  ...GROUPS.flatMap((_, g): Array<[Change[], Change[]]> => [
    [side(g, 0), []],
    [[], side(g, 1)],
  ]),
  ...GROUPS.flatMap((_, mine) =>
    GROUPS.flatMap((__, theirs) =>
      (mine === theirs ? [0, 1] : [(mine + theirs) % 2]).map((variant): [Change[], Change[]] => [
        side(mine, 0),
        side(theirs, variant),
      ]),
    ),
  ),
];

function apply(state: State, list: Change[]): State {
  const out: State = { ...state, inputs: [...state.inputs], children: { ...state.children } };
  for (const one of list) {
    if ('value' in one && one.target === 'K1') out.k1 = one.value;
    else if ('value' in one) out.inputs[Number(one.target.slice(1)) - 2] = one.value;
    else if ('times' in one && one.target === 'array') out.arrayTimes = one.times;
    else if ('times' in one) out.children[Number(one.target.slice(1))] = one.times;
    else if ('offset' in one) out.cfOffset = one.offset;
    else out.dvExtra = one.extra;
  }
  return out;
}

/** The workbook as Excel saves it in this state, every value computed. */
function build(state: State): Buffer {
  const rows: string[] = [];
  rows.push(`<row r="1"><c r="K1"><v>${state.k1}</v></c></row>`);
  for (let r = 2; r <= 6; r++) {
    const a = state.inputs[r - 2];
    const times = state.children[r];
    const b =
      r === 2
        ? `<c r="B2"><f t="shared" ref="B2:B6" si="0">A2*2</f><v>${a * 2}</v></c>`
        : times
          ? `<c r="B${r}"><f>A${r}*${times}</f><v>${a * times}</v></c>`
          : `<c r="B${r}"><f t="shared" si="0"/><v>${a * 2}</v></c>`;
    const c =
      r === 2
        ? `<c r="C2"><f t="array" ref="C2:C3">A2:A3*${state.arrayTimes}</f><v>${a * state.arrayTimes}</v></c>`
        : r === 3
          ? `<c r="C3"><v>${a * state.arrayTimes}</v></c>`
          : '';
    const k2 = r === 2 ? '<c r="K2"><v>50</v></c>' : '';
    rows.push(`<row r="${r}"><c r="A${r}"><v>${a}</v></c>${b}${c}${k2}</row>`);
  }
  const offset = state.cfOffset ? `+${state.cfOffset}` : '';
  const extra = state.dvExtra ? `+${state.dvExtra}` : '';
  const tail =
    `<conditionalFormatting sqref="A2:A6"><cfRule type="expression" priority="1"><formula>A2&gt;$K$1${offset}</formula></cfRule></conditionalFormatting>` +
    `<dataValidations count="1"><dataValidation type="whole" operator="between" allowBlank="1" sqref="A2:A6"><formula1>0</formula1><formula2>$K$2${extra}</formula2></dataValidation></dataValidations>`;
  return buildZip(workbookParts([worksheet(`<sheetData>${rows.join('')}</sheetData>${tail}`)]));
}

/** What the state says of each target, as the merged model holds it. */
function read(model: WorkbookModel) {
  const sheet = model.sheets[0];
  const cell = (r: number, c: number) => sheet.cells[`${r}:${c}`];
  return {
    inputs: [2, 3, 4, 5, 6].map((r) => cell(r, 1)?.value),
    shared: [3, 4, 5, 6].map((r) => cell(r, 2)?.formula),
    array: cell(2, 3)?.formula,
    cf: sheet.conditionalFormats?.[0]?.xml.match(/<formula>([^<]*)<\/formula>/)?.[1],
    dv: sheet.validations?.[0]?.xml.match(/<formula2>([^<]*)<\/formula2>/)?.[1],
    k1: cell(1, 11)?.value,
  };
}

const expected = (state: State) => ({
  inputs: state.inputs,
  shared: [3, 4, 5, 6].map((r) => `A${r}*${state.children[r] ?? 2}`),
  array: `A2:A3*${state.arrayTimes}`,
  cf: `A2&gt;$K$1${state.cfOffset ? `+${state.cfOffset}` : ''}`,
  dv: `$K$2${state.dvExtra ? `+${state.dvExtra}` : ''}`,
  k1: state.k1,
});

/** The starting point, as a file and as read: the same in every case, so built and read once. */
const BASE_FILE = build(BASE);
const baseModel = xlsxEngine.parse(BASE_FILE);

/** Merges Main's changes `mine` with the draft's `theirs` and holds the result to the law. */
async function check(mine: Change[], theirs: Change[]): Promise<void> {
  const mainState = apply(BASE, mine);
  const draftState = apply(BASE, theirs);
  const files = [BASE_FILE, build(mainState), build(draftState)];
  const [base, main, draft] = await Promise.all([
    baseModel,
    ...files.slice(1).map((file) => xlsxEngine.parse(file)),
  ]);
  // the conflicts alone are read from this first merge: they are found before any recalculation,
  // so it is not run (the merge below, which is written, recalculates)
  const found = mergeWorkbooks(base, main, draft, {}, { recalc: false });
  // each conflict decided as Main, as a person deciding them would send it
  const result = xlsxEngine.merge(
    base,
    main,
    draft,
    Object.fromEntries(
      found.conflicts.map((conflict) => [
        conflict.id,
        conflict.options.some((option) => option.key === 'main') ? 'main' : conflict.options[0].key,
      ]),
    ),
  );
  const what = JSON.stringify({ mine, theirs });
  // the targets both changed, to different things (a value set to what it was is no change)
  const changesBase = (one: Change) =>
    JSON.stringify(expected(apply(BASE, [one]))) !== JSON.stringify(expected(BASE));
  const clash = mine.filter((one) => {
    const other = theirs.find((two) => two.target === one.target);
    return (
      other &&
      changesBase(one) &&
      changesBase(other) &&
      JSON.stringify(other) !== JSON.stringify(one)
    );
  });
  if (!clash.length) expect(result.conflicts, what).toEqual([]);
  else expect(result.conflicts.length, what).toBeGreaterThan(0);
  // every conflict decided Main’s way: the draft’s changes, then those of Main’s that change something
  const want = expected(apply(apply(BASE, theirs), mine.filter(changesBase)));
  const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
  const again = await xlsxEngine.parse(written.buffer);
  expect(read(again), what).toEqual(want);
  expect(result.selfCheck(again).residue, what).toEqual([]);
}

describe('did this side change this cell: shared and array formulas, rule formulas', () => {
  // cross-side edits of nearby rows the generated test found: an input lost, or a row conflict
  it.each<[Change[], Change[]]>([
    [
      [
        { target: 'A5', value: 2 },
        { target: 'A4', value: 1 },
      ],
      [{ target: 'B4', times: 3 }],
    ],
    [
      [{ target: 'B4', times: 3 }],
      [
        { target: 'A5', value: 2 },
        { target: 'B4', times: 3 },
      ],
    ],
    [
      [{ target: 'B5', times: 3 }],
      [
        { target: 'A5', value: 2 },
        { target: 'B4', times: 3 },
      ],
    ],
    [[{ target: 'A3', value: 1 }], [{ target: 'array', times: 20 }]],
  ])('fixed: Main %j, the draft %j', async (mine, theirs) => {
    await check(mine, theirs);
  });

  // every target of Main's against every target of the draft's, the same target both with the same
  // value and with another: 29 cases, four targets a side (it drew 80 at random, a few targets a
  // side, no pair of targets sure to meet, and merged each twice, both recalculating)
  it('generated: only the same thing changed differently is a conflict; the rest arrives', async () => {
    // each target in one group, no group holding a row's input with its own formula
    expect(GROUPS.flat().toSorted()).toEqual(TARGETS.toSorted());
    for (const group of GROUPS)
      expect(
        group.filter((one) => one.startsWith('A') && group.includes(`B${one.slice(1)}`)),
      ).toEqual([]);
    for (const [mine, theirs] of CASES) await check(mine, theirs);
  });
});
