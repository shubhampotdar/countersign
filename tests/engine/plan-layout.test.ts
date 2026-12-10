/**
 * The self-check takes where each side's rows and columns landed from the
 * merge's plan (xlsx/plan-layout.ts) instead of aligning each side with the
 * file read back, which was most of its cost. Two things must hold: the
 * plan's layout is the one aligning would have found, on merges that move
 * rows, columns and sheets; and a file that is not what the plan says is
 * still caught, whether the layout is taken or set aside.
 */
import { describe, expect, it } from 'vitest';
import { buildDiffContext, type DiffContext } from '../../src/engine/xlsx/diff';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { planLayout } from '../../src/engine/xlsx/plan-layout';
import { selfCheckXlsx } from '../../src/engine/xlsx/selfcheck';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
import { makeXlsx, sheetNamed, type Spec } from '../helpers';

type Row = Array<string | number | null>;

const grid = (
  rows: number,
  cols = 4,
  at = (r: number, c: number): string | number => r * 10 + c,
): Row[] =>
  Array.from({ length: rows }, (_, r) =>
    Array.from({ length: cols }, (_cell, c) => (r === 0 ? `Head ${c}` : at(r, c))),
  );
const inserted = (rows: Row[], at: number, row: Row): Row[] => [
  ...rows.slice(0, at),
  row,
  ...rows.slice(at),
];
const without = (rows: Row[], at: number): Row[] => [...rows.slice(0, at), ...rows.slice(at + 1)];
const withColumn = (rows: Row[], at: number): Row[] =>
  rows.map((row, r) => [...row.slice(0, at), r === 0 ? 'New' : 1000 + r, ...row.slice(at)]);

const BASE = grid(12);
const CASES: Array<[string, Spec, Spec, Spec]> = [
  [
    'Main inserts a row, the draft deletes one and changes a cell',
    { S: BASE },
    { S: inserted(BASE, 3, ['Added', 1, 2, 3]) },
    { S: without(BASE, 9).map((row, r) => (r === 5 ? ['x', ...row.slice(1)] : row)) },
  ],
  [
    'both insert rows in different places',
    { S: BASE, T: grid(5) },
    { S: inserted(BASE, 2, ['M', 1, 1, 1]), T: grid(5) },
    { S: inserted(BASE, 10, ['D', 2, 2, 2]), T: inserted(grid(5), 1, ['D', 3, 3, 3]) },
  ],
  [
    'the draft inserts a column, Main changes a cell',
    { S: BASE },
    { S: BASE.map((row, r) => (r === 4 ? [...row.slice(0, 3), -1] : row)) },
    { S: withColumn(BASE, 2) },
  ],
  [
    'the draft adds a sheet, Main deletes one',
    { S: BASE, T: grid(5) },
    { S: inserted(BASE, 6, ['M', 1, 1, 1]) },
    // a new sheet unlike the deleted one: aligning takes a deleted sheet and a new one this
    // alike for one sheet renamed, where the plan knows Main deleted it
    { S: BASE, T: grid(5), U: grid(3, 2, (r, c) => `note ${r}.${c}`) },
  ],
];

/** Each old line's new line under a layout, for every line of every sheet of `from`. */
function placesOf(context: DiffContext, from: WorkbookModel): Record<string, Array<number | null>> {
  const out: Record<string, Array<number | null>> = {};
  for (const sheet of from.sheets) {
    const transform = context.transforms.get(sheet.name.toLowerCase());
    out[sheet.name] = [
      transform?.newName ?? null,
      ...Array.from({ length: sheet.rowCount }, (_, r) => transform?.rows.get(r + 1) || null),
      ...Array.from(
        { length: sheet.colCount },
        (_, c) => -(transform?.cols.get(c + 1) || 0) || null,
      ),
    ] as Array<number | null>;
  }
  return out;
}

async function merged(base: Spec, main: Spec, draft: Spec) {
  const files = await Promise.all([base, main, draft].map((spec) => makeXlsx(spec)));
  const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
  const result = mergeWorkbooks(b, m, d, {});
  expect(result.unresolved).toEqual([]);
  const written = await xlsxEngine
    .merge(b, m, d, {})
    .write({ base: files[0], main: files[1], branch: files[2] });
  const back = await xlsxEngine.parse(written.buffer);
  const check = (model: WorkbookModel, plan = true) =>
    selfCheckXlsx(b, m, d, model, result.conflicts, {
      baseToMain: result.diffMain,
      baseToDraft: result.diffBranch,
      contexts: result.contexts,
      plan: plan ? result.plan : undefined,
    });
  return { sides: { base: b, main: m, branch: d } as const, result, back, check };
}

describe('the plan’s layout is the one aligning finds', () => {
  it.each(CASES)('%s', async (_, base, main, draft) => {
    const { sides, result, back, check } = await merged(base, main, draft);
    for (const side of ['base', 'main', 'branch'] as const) {
      const layout = planLayout(result.plan, side, sides[side], back);
      expect(layout, side).toBeDefined();
      expect(placesOf(layout as DiffContext, sides[side]), side).toEqual(
        placesOf(buildDiffContext(sides[side], back), sides[side]),
      );
    }
    expect(check(back).residue).toEqual([]);
    expect(check(back, false).residue).toEqual([]);
  });
});

/** A copy of the merged model with its first sheet changed by `edit`. */
const tampered = (back: WorkbookModel, edit: (cells: WorkbookModel['sheets'][0]) => void) => {
  const copy = structuredClone(back);
  edit(copy.sheets[0]);
  return copy;
};

describe('a file that is not what the plan says is still caught', () => {
  const [, base, main, draft] = CASES[0];

  it('a cell of Main’s change put back to the starting point’s value', async () => {
    const { back, check } = await merged(base, main, draft);
    const bad = tampered(back, (sheet) => {
      const row = Object.values(sheet.cells).find((cell) => cell.value === 'Added');
      if (row) row.value = 'Gone';
    });
    expect(check(bad).residue).not.toEqual([]);
  });

  it('a row emptied', async () => {
    const { back, check } = await merged(base, main, draft);
    const bad = tampered(back, (sheet) => {
      for (const [key, cell] of Object.entries(sheet.cells))
        if (cell.r === 8) delete sheet.cells[key];
    });
    expect(check(bad).residue).not.toEqual([]);
  });

  it('a row past the plan’s: the layout is set aside and the row is named', async () => {
    const { sides, result, back, check } = await merged(base, main, draft);
    const bad = tampered(back, (sheet) => {
      sheet.rowCount += 1;
      sheet.cells[`A${sheet.rowCount}`] = { r: sheet.rowCount, c: 1, value: 'stray' };
    });
    expect(planLayout(result.plan, 'main', sides.main, bad)).toBeUndefined();
    expect(check(bad).residue).not.toEqual([]);
  });

  it('the sheets in another order: the layout is set aside', async () => {
    const [, b, m, d] = CASES[1];
    const { sides, result, back } = await merged(b, m, d);
    const bad = structuredClone(back);
    bad.sheets.reverse();
    expect(planLayout(result.plan, 'main', sides.main, bad)).toBeUndefined();
    expect(sheetNamed(back, 'T')).toBeDefined();
  });
});
