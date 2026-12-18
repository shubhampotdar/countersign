/**
 * Rows both sides added under one key (the twenty-third review, shoulds 3
 * and 4). A record a side moved is no row it added, so a sort beside the
 * other side's new row asks nothing and keeps the sort. One record added by
 * both, in different places, is in the merge once: folded when the rows hold
 * the same, asked when they differ; each answer passes the self-check.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Row = Array<string | number>;
const LETTERS = 'ABCD';

const cell = (at: string, v: string | number) =>
  typeof v === 'number'
    ? `<c r="${at}"><v>${v}</v></c>`
    : `<c r="${at}" t="inlineStr"><is><t>${v}</t></is></c>`;

function book(rows: Row[]): Buffer {
  const xml = rows
    .map(
      (row, r) =>
        `<row r="${r + 1}">${row.map((v, c) => cell(`${LETTERS[c]}${r + 1}`, v)).join('')}</row>`,
    )
    .join('');
  return buildZip(workbookParts([worksheet(`<sheetData>${xml}</sheetData>`)]));
}

const HEAD: Row = ['ID', 'Name', 'Region', 'Amount'];
const BASE: Row[] = [
  HEAD,
  ['A101', 'Ash', 'North', 10],
  ['A102', 'Birch', 'South', 20],
  ['A103', 'Cedar', 'East', 30],
  ['A104', 'Dogwood', 'West', 40],
  ['A105', 'Elm', 'North', 50],
];
const byAmountDown = (rows: Row[]): Row[] => [
  rows[0],
  ...rows.slice(1).toSorted((x, y) => Number(y[3]) - Number(x[3])),
];

/** The merge with each answer to its questions (all first, all second, ...): conflicts, and the rows written. */
async function merges(
  base: Row[],
  main: Row[],
  draft: Row[],
  rowKeys: Array<{ sheet: string; column: number }> = [],
) {
  const files = { base: book(base), main: book(main), branch: book(draft) };
  const [b, m, d] = await Promise.all(
    [files.base, files.main, files.branch].map((file) => xlsxEngine.parse(file)),
  );
  const first = xlsxEngine.merge(b, m, d, {}, { rowKeys });
  const answers = first.conflicts.length
    ? Math.max(...first.conflicts.map((c) => c.options.length))
    : 1;
  const out: Array<{ conflicts: number; ok: boolean; rows: Row[] }> = [];
  for (let i = 0; i < answers; i++) {
    const decisions = Object.fromEntries(
      first.conflicts.map((c) => [c.id, c.options[Math.min(i, c.options.length - 1)].key]),
    );
    const result = xlsxEngine.merge(b, m, d, decisions, { rowKeys });
    const written = await result.write(files);
    const model = await xlsxEngine.parse(written.buffer);
    const check = result.selfCheck(model);
    const sheet = model.sheets[0];
    const rows: Row[] = [];
    for (let r = 1; r <= sheet.rowCount; r++)
      rows.push(
        [1, 2, 3, 4].map((c) => (sheet.cells[`${r}:${c}`]?.value as string | number) ?? ''),
      );
    out.push({ conflicts: first.conflicts.length, ok: check.ok, rows });
  }
  return out;
}

describe('a sort beside the other side’s new row (should 3)', () => {
  it.each([
    ['no key', []],
    ['keyed by ID', [{ sheet: 'S1', column: 1 }]],
  ])(
    'Main sorts, the draft adds a second A103: nothing asked, the sort kept (%s)',
    async (_, keys) => {
      const [only] = await merges(
        BASE,
        byAmountDown(BASE),
        [...BASE, ['A103', 'Cedar2', 'East', 31]],
        keys,
      );
      expect(only.conflicts).toBe(0);
      expect(only.ok).toBe(true);
      expect(only.rows).toEqual([...byAmountDown(BASE), ['A103', 'Cedar2', 'East', 31]]);
    },
  );
});

const mainAdds = (row: Row): Row[] => [...BASE, row];
const draftAdds = (row: Row): Row[] => [...BASE.slice(0, 2), row, ...BASE.slice(2)];

describe('one record added by both, in different places (should 4)', () => {
  it('the same row: one row, Main’s, nothing asked', async () => {
    const [only] = await merges(
      BASE,
      mainAdds(['A106', 'Fir', 'South', 60]),
      draftAdds(['A106', 'Fir', 'South', 60]),
    );
    expect(only.conflicts).toBe(0);
    expect(only.ok).toBe(true);
    expect(only.rows.filter((row) => row[0] === 'A106')).toEqual([['A106', 'Fir', 'South', 60]]);
    expect(only.rows.at(-1)).toEqual(['A106', 'Fir', 'South', 60]);
  });

  it('different values: asked, and every answer passes the check', async () => {
    const all = await merges(
      BASE,
      mainAdds(['A106', 'Fir', 'South', 60]),
      draftAdds(['A106', 'Fir', 'South', 66]),
    );
    expect(all.map((one) => one.conflicts)).toEqual([1, 1, 1]);
    expect(all.every((one) => one.ok)).toBe(true);
    const a106 = all.map((one) => one.rows.filter((row) => row[0] === 'A106').map((row) => row[3]));
    expect(a106[0]).toEqual([60]);
    expect(a106[1]).toEqual([66]);
    expect(a106[2].toSorted()).toEqual([60, 66]);
  });
});

describe('a key one side gave a record, which the other side’s new row holds (minor 6)', () => {
  it('Main renames A102 to A106, the draft adds A106: asked; each answer passes the check', async () => {
    const renamed = BASE.map((row) => (row[0] === 'A102' ? ['A106', ...row.slice(1)] : row));
    const all = await merges(BASE, renamed, mainAdds(['A106', 'Fir', 'South', 60]));
    expect(all.map((one) => one.conflicts)).toEqual([1, 1]);
    expect(all.every((one) => one.ok)).toBe(true);
    const names = all.map((one) =>
      one.rows.filter((row) => row[0] === 'A106').map((row) => row[1]),
    );
    expect(names).toEqual([['Birch'], ['Birch', 'Fir']]);
  });
});
