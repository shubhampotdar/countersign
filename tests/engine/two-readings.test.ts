/**
 * Two readings of one side's rows (the fourteenth review's follow-up): where
 * two pairings explain a side's change about equally and the other side
 * edited a row whose record differs between them, the merge names both
 * readings in a conflict instead of choosing one silently.
 *
 * - Inputs pasted one row up (a rolling window) read as values typed over the
 *   rows or as a row deleted at the top and one added at the end; an edit to
 *   row 4 lands on a different record in each.
 * - Names swapped between two rows read as the names corrected in place or as
 *   the records moved past each other; an edit to one of those rows lands on a
 *   different record in each.
 *
 * Where the other side edited nothing in the disputed rows, the merge chooses
 * as before. A row cleared in place is that row, empty: nothing below moves
 * up (the written file is read by row number, so an empty row shows).
 */
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Value = string | number | { f: string; v: number } | '';
type Row = Value[];
const LETTERS = 'ABCDEFGHIJ';

function cell(at: string, value: Value): string {
  if (value === '') return '';
  if (typeof value === 'number') return `<c r="${at}"><v>${value}</v></c>`;
  if (typeof value === 'string') return `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`;
  return `<c r="${at}"><f>${value.f}</f><v>${value.v}</v></c>`;
}

function book(rows: Row[]): Buffer {
  const xml = rows
    .map((row, r) => {
      const cells = row.map((v, c) => cell(`${LETTERS[c]}${r + 1}`, v)).join('');
      // a row with nothing in it has no element, as Excel writes it
      return cells ? `<row r="${r + 1}">${cells}</row>` : '';
    })
    .join('');
  return buildZip(workbookParts([worksheet(`<sheetData>${xml}</sheetData>`)]));
}

/** What a written cell shows: its formula, or its value; '' when empty. */
const shown = (c: { formula?: string; value?: unknown } | undefined): string | number =>
  c?.formula !== undefined ? `=${c.formula}` : ((c?.value as string | number | undefined) ?? '');

async function merged(
  base: Row[],
  main: Row[],
  draft: Row[],
  decisions: Record<string, string> = {},
): Promise<{ conflicts: string[]; ids: string[]; rows: Array<Array<string | number>> }> {
  const files = [book(base), book(main), book(draft)];
  const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, decisions);
  const open = result.conflicts.filter((c) => c.resolution === undefined);
  if (open.length)
    return { conflicts: open.map((c) => c.description), ids: open.map((c) => c.id), rows: [] };
  const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
  const model = await xlsxEngine.parse(written.buffer);
  expect(result.selfCheck(model).ok).toBe(true);
  const sheet = model.sheets[0];
  const width = Math.max(...[base, main, draft].flat().map((row) => row.length));
  const rows: Array<Array<string | number>> = [];
  // by row number: a row with nothing in it reads as empty cells, never skipped
  for (let r = 1; r <= sheet.rowCount; r++)
    rows.push(Array.from({ length: width }, (_, c) => shown(sheet.cells[`${r}:${c + 1}`])));
  return { conflicts: [], ids: [], rows };
}

/** Inputs in A with B = A times a rate per row, as formulas. */
const calc = (inputs: number[], times: Record<number, number> = {}): Row[] => [
  ['Input', 'Calc'],
  ...inputs.map((v, i): Row => {
    const t = times[i + 2] ?? 2;
    return [v, { f: `A${i + 2}*${t}`, v: v * t }];
  }),
];
/** Inputs in A with a rate typed in B. */
const rated = (inputs: number[], rates: number[]): Row[] => [
  ['Input', 'Rate'],
  ...inputs.map((v, i): Row => [v, rates[i]]),
];
const BASE = [4, 7, 2, 9, 5];
const ROLLED = [7, 2, 9, 5, 1];

const HEAD: Row = ['Name', 'Region', 'Status', 'Amount'];
const PEOPLE: Row[] = [
  ['Alice', 'North', 'Open', 100],
  ['Bob', 'South', 'Open', 200],
  ['Carol', 'East', 'Open', 300],
  ['Dave', 'West', 'Open', 400],
  ['Erin', 'North', 'Open', 500],
];
const edit = (rows: Row[], i: number, c: number, v: Value): Row[] =>
  rows.map((row, j) => (j === i ? row.map((x, q) => (q === c ? v : x)) : [...row]));

describe('inputs pasted one row up, the other side editing one of those rows', () => {
  it('S1: Main pastes the series up a row; the draft makes B4 =A4*3: a conflict naming both readings', async () => {
    const out = await merged(calc(BASE), calc(ROLLED), calc(BASE, { 4: 3 }));
    expect(out.conflicts).toHaveLength(1);
    expect(out.conflicts[0]).toMatch(/either .+ or .+; (the|this) draft edited row 4/i);
  });

  it('S2: the draft pastes the series up a row; Main makes B4 =A4*3: a conflict naming both readings', async () => {
    const out = await merged(calc(BASE), calc(BASE, { 4: 3 }), calc(ROLLED));
    expect(out.conflicts).toHaveLength(1);
    expect(out.conflicts[0]).toMatch(/either .+ or .+; Main edited row 4/i);
  });

  it('S3: Main pastes the inputs up a row; the draft retypes the rate on row 4: a conflict', async () => {
    const flat = [0.1, 0.1, 0.1, 0.1, 0.1];
    const out = await merged(
      rated(BASE, flat),
      rated(ROLLED, flat),
      rated(BASE, [0.1, 0.1, 0.2, 0.1, 0.1]),
    );
    expect(out.conflicts).toHaveLength(1);
    expect(out.conflicts[0]).toMatch(/either .+ or .+; (the|this) draft edited row 4/i);
  });

  it('Main pastes the series up a row; the draft edits only the heading: merged as before, no conflict', async () => {
    const draft = calc(BASE);
    draft[0] = ['Input', 'Doubled'];
    const out = await merged(calc(BASE), calc(ROLLED), draft);
    expect(out.conflicts).toEqual([]);
    expect(out.rows[0]).toEqual(['Input', 'Doubled']);
    expect(out.rows.slice(1).map((row) => row[0])).toEqual(ROLLED);
  });
});

describe('names swapped between rows, the other side editing one of them', () => {
  it('K2: the draft swaps the names Alice and Bob; Main edits row 3: a conflict naming both readings', async () => {
    const draft = edit(edit(PEOPLE, 0, 0, 'Bob'), 1, 0, 'Alice');
    const out = await merged(
      [HEAD, ...PEOPLE],
      [HEAD, ...edit(PEOPLE, 1, 3, 250)],
      [HEAD, ...draft],
    );
    expect(out.conflicts).toHaveLength(1);
    expect(out.conflicts[0]).toMatch(/either .+ or .+; Main edited row 3/i);
  });

  it('the draft renames Bob to Robert (no other row is Robert); Main edits his amount: merged', async () => {
    const out = await merged(
      [HEAD, ...PEOPLE],
      [HEAD, ...edit(PEOPLE, 1, 3, 250)],
      [HEAD, ...edit(PEOPLE, 1, 0, 'Robert')],
    );
    expect(out.conflicts).toEqual([]);
    expect(out.rows[2]).toEqual(['Robert', 'South', 'Open', 250]);
  });

  it('the draft sorts the rows; Main closes Carol: the moved-row conflict as before, not two readings', async () => {
    // a move the merge cannot follow is its own conflict already (row-delete-edit, kept next to the copy)
    const out = await merged(
      [HEAD, ...PEOPLE],
      [HEAD, ...edit(PEOPLE, 2, 2, 'Closed')],
      [HEAD, ...PEOPLE.toReversed()],
    );
    expect(out.conflicts).toHaveLength(1);
    expect(out.conflicts[0]).toMatch(/cannot follow a moved row/);
    expect(out.conflicts[0]).not.toMatch(/either/);
  });

  it('the draft deletes Bob; Main edits Dave: merged, nothing disputed', async () => {
    const out = await merged(
      [HEAD, ...PEOPLE],
      [HEAD, ...edit(PEOPLE, 3, 3, 444)],
      [HEAD, ...PEOPLE.filter((_, i) => i !== 1)],
    );
    expect(out.conflicts).toEqual([]);
    expect(out.rows.slice(1)).toEqual(edit(PEOPLE, 3, 3, 444).filter((_, i) => i !== 1));
  });
});

describe('a row cleared in place', () => {
  it('C3: Main clears Carol; the draft edits Dave and renames Bob: Carol stays, empty, nothing moves up', async () => {
    const main = [HEAD, PEOPLE[0], PEOPLE[1], ['', '', '', ''], PEOPLE[3], PEOPLE[4]];
    const draft = [HEAD, ...edit(edit(PEOPLE, 3, 3, 444), 1, 0, 'Robert')];
    const out = await merged([HEAD, ...PEOPLE], main, draft);
    expect(out.conflicts).toEqual([]);
    expect(out.rows).toEqual([
      HEAD,
      PEOPLE[0],
      ['Robert', 'South', 'Open', 200],
      ['', '', '', ''],
      ['Dave', 'West', 'Open', 444],
      PEOPLE[4],
    ]);
  });
});

describe('deciding which reading was meant', () => {
  const s1 = [calc(BASE), calc(ROLLED), calc(BASE, { 4: 3 })] as [Row[], Row[], Row[]];

  it("S1, values typed over: the rolled inputs, the draft's B4 =A4*3 still on row 4", async () => {
    const [id] = (await merged(...s1)).ids;
    const out = await merged(...s1, { [id]: 'stay' });
    expect(out.conflicts).toEqual([]);
    expect(out.rows).toEqual([
      ['Input', 'Calc'],
      [7, '=A2*2'],
      [2, '=A3*2'],
      [9, '=A4*3'],
      [5, '=A5*2'],
      [1, '=A6*2'],
    ]);
  });

  it("S1, rows deleted and added: the draft's edit follows its record (input 2) to row 3", async () => {
    const [id] = (await merged(...s1)).ids;
    const out = await merged(...s1, { [id]: 'follow' });
    expect(out.conflicts).toEqual([]);
    expect(out.rows[2]).toEqual([2, '=A3*3']);
    expect(out.rows[3]).toEqual([9, '=A4*2']);
  });

  it("K2, names corrected: Main's 250 stays on its row, now named Alice", async () => {
    const k2 = [
      [HEAD, ...PEOPLE],
      [HEAD, ...edit(PEOPLE, 1, 3, 250)],
      [HEAD, ...edit(edit(PEOPLE, 0, 0, 'Bob'), 1, 0, 'Alice')],
    ] as [Row[], Row[], Row[]];
    const [id] = (await merged(...k2)).ids;
    const out = await merged(...k2, { [id]: 'stay' });
    expect(out.conflicts).toEqual([]);
    expect(out.rows.slice(1, 3)).toEqual([
      ['Bob', 'North', 'Open', 100],
      ['Alice', 'South', 'Open', 250],
    ]);
  });

  it('K2, records moved: Bob keeps his row, and the draft then gave him 100 where Main gave 250: that cell is asked', async () => {
    const k2 = [
      [HEAD, ...PEOPLE],
      [HEAD, ...edit(PEOPLE, 1, 3, 250)],
      [HEAD, ...edit(edit(PEOPLE, 0, 0, 'Bob'), 1, 0, 'Alice')],
    ] as [Row[], Row[], Row[]];
    const [id] = (await merged(...k2)).ids;
    const out = await merged(...k2, { [id]: 'follow' });
    expect(out.conflicts).toHaveLength(1);
    expect(out.conflicts[0]).toMatch(/Both Main and this draft changed this cell/);
  });
});

describe('generated: the two shapes, with roles either way round', () => {
  it('inputs pasted one row up: the merge asks when the other side edited a pasted row; else it merges', async () => {
    let asked = 0;
    await fc.assert(
      fc.asyncProperty(
        fc.uniqueArray(fc.integer({ min: 1, max: 999 }), { minLength: 5, maxLength: 11 }),
        fc.boolean(),
        fc.boolean(),
        fc.nat(20),
        fc.boolean(),
        async (values, mainPastes, formulas, at, inRows) => {
          const inputs = values.slice(0, -1);
          const rolled = [...inputs.slice(1), values[values.length - 1]];
          const sheet = (xs: number[], edited?: number): Row[] =>
            formulas
              ? calc(xs, edited === undefined ? {} : { [edited]: 3 })
              : rated(
                  xs,
                  xs.map((_, i) => (i + 2 === edited ? 0.2 : 0.1)),
                );
          // the editing side changes one data row (2..n+1), or only the heading
          const row = 2 + (at % inputs.length);
          const edited = (xs: number[]): Row[] => {
            if (inRows) return sheet(xs, row);
            const out = sheet(xs);
            out[0] = ['Input', 'Changed'];
            return out;
          };
          const [main, draft] = mainPastes
            ? [sheet(rolled), edited(inputs)]
            : [edited(inputs), sheet(rolled)];
          const out = await merged(sheet(inputs), main, draft);
          if (!inRows) {
            expect(out.conflicts).toEqual([]);
            expect(out.rows.slice(1).map((r) => r[0])).toEqual(rolled);
            return;
          }
          asked++;
          // the reading asked first; where the edited row is the top one, which the chosen reading
          // deletes, that reading's own question follows (deleted on one side, edited on the other)
          expect(out.conflicts[0]).toMatch(new RegExp(`either .+ or .+ edited row ${row}\\.$`));
          expect(out.conflicts.length).toBe(row === 2 ? 2 : 1);
          // values typed over: the edit stays on its row, under the new input
          const decided = await merged(sheet(inputs), main, draft, { [out.ids[0]]: 'stay' });
          expect(decided.conflicts).toEqual([]);
          const wanted = sheet(rolled, row).map((r) =>
            r.map((v) => (typeof v === 'object' ? `=${v.f}` : v)),
          );
          expect(decided.rows).toEqual(wanted);
        },
      ),
      { numRuns: 60 },
    );
    expect(asked).toBeGreaterThan(0);
  }, 120_000);

  it('two names swapped: the merge asks when the other side edited one of those rows; else it merges', async () => {
    await fc.assert(
      fc.asyncProperty(
        fc.integer({ min: 4, max: 9 }),
        fc.nat(20),
        fc.nat(20),
        fc.nat(20),
        fc.boolean(),
        async (count, i0, j0, k0, mainSwaps) => {
          const people: Row[] = Array.from({ length: count }, (_, i) => [
            ['Alice', 'Bob', 'Carol', 'Dave', 'Erin', 'Frank', 'Gina', 'Hank', 'Ivy'][i],
            `R${i}`,
            'Open',
            100 * (i + 1),
          ]);
          const i = i0 % count;
          const j = (i + 1 + (j0 % (count - 1))) % count;
          const k = k0 % count;
          const swapped = edit(edit(people, i, 0, people[j][0]), j, 0, people[i][0]);
          const amended = edit(people, k, 3, 1);
          const [main, draft] = mainSwaps ? [swapped, amended] : [amended, swapped];
          const out = await merged([HEAD, ...people], [HEAD, ...main], [HEAD, ...draft]);
          if (k === i || k === j) {
            expect(out.conflicts).toHaveLength(1);
            expect(out.conflicts[0]).toMatch(
              /either corrected the names .+ or moved those records/,
            );
            return;
          }
          expect(out.conflicts).toEqual([]);
          expect(out.rows).toEqual([HEAD, ...edit(swapped, k, 3, 1)]);
        },
      ),
      { numRuns: 60 },
    );
  }, 120_000);
});

/** The first conflict's options, key to label; it must be a two-readings conflict. */
async function options(base: Row[], main: Row[], draft: Row[]) {
  const files = [book(base), book(main), book(draft)];
  const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
  const [conflict] = xlsxEngine.merge(b, m, d, {}).conflicts;
  expect(conflict.kind).toBe('row-reading');
  return Object.fromEntries(conflict.options.map((option) => [option.key, option.label]));
}

describe('each option says where the other side’s edit lands', () => {
  it('S1: follow takes B4 (=A4*3) to row 3 with input 2; stay keeps it on row 4, now input 9', async () => {
    const labels = await options(calc(BASE), calc(ROLLED), calc(BASE, { 4: 3 }));
    expect(Object.keys(labels)).toEqual(['follow', 'stay']);
    expect(labels.follow).toBe(
      'Main deleted row 2 and added row 6: the draft’s B4 (=A4*3) goes to row 3, with its record (2 · 4)',
    );
    expect(labels.stay).toBe(
      'Main typed new values into rows 2–6: the draft’s B4 (=A4*3) stays on row 4, which now holds 9 · 18',
    );
  });

  it('K2: stay keeps 250 on row 3, now Alice; follow takes it to row 2 with Bob, asked again as rows replaced', async () => {
    const labels = await options(
      [HEAD, ...PEOPLE],
      [HEAD, ...edit(PEOPLE, 1, 3, 250)],
      [HEAD, ...edit(edit(PEOPLE, 0, 0, 'Bob'), 1, 0, 'Alice')],
    );
    expect(Object.keys(labels)).toEqual(['stay', 'follow']);
    expect(labels.stay).toBe(
      'This draft corrected the names in rows 2 and 3: Main’s D3 (250) stays on row 3, which now holds Alice · South · Open · 200',
    );
    expect(labels.follow).toMatch(
      /^This draft moved those records: Main’s D3 \(250\) goes to row 2, with its record \(Bob · North · Open · 100\)/,
    );
  });
});

/** The first conflict's options, key to the lines it writes. */
async function lines(base: Row[], main: Row[], draft: Row[]) {
  const files = [book(base), book(main), book(draft)];
  const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
  const [conflict] = xlsxEngine.merge(b, m, d, {}).conflicts;
  return Object.fromEntries(conflict.options.map((option) => [option.key, option.lines]));
}

describe('each option lists the rows as it writes them', () => {
  it('S1: follow writes =A3*3 beside input 2; stay writes =A4*3 beside input 9', async () => {
    expect(await lines(calc(BASE), calc(ROLLED), calc(BASE, { 4: 3 }))).toEqual({
      follow: ['7 · 14', '2 · =A3*3', '9 · 18', '5 · 10', '1 · 2'],
      stay: ['7 · 14', '2 · 4', '9 · =A4*3', '5 · 10', '1 · 2'],
    });
  });

  it('K2: stay writes 250 on the row now named Alice; follow writes it on Bob’s', async () => {
    expect(
      await lines(
        [HEAD, ...PEOPLE],
        [HEAD, ...edit(PEOPLE, 1, 3, 250)],
        [HEAD, ...edit(edit(PEOPLE, 0, 0, 'Bob'), 1, 0, 'Alice')],
      ),
    ).toEqual({
      stay: ['Bob · North · Open · 100', 'Alice · South · Open · 250'],
      follow: ['Bob · North · Open · 250', 'Alice · South · Open · 200'],
    });
  });
});
