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

describe('the comparison says how it matched rows (R3)', () => {
  it('a series pasted one row up: matched by content, the rows another reading pairs otherwise named', async () => {
    const [a, b] = await Promise.all(
      [book(calc(BASE)), book(calc(ROLLED))].map((file) => xlsxEngine.parse(file)),
    );
    const matching = xlsxEngine.diff(a, b).sheets[0].rowMatching;
    expect(matching?.by).toBe('content');
    expect(matching?.uncertain.length).toBeGreaterThan(0);
    expect(matching?.uncertain).toEqual([...(matching?.uncertain ?? [])].toSorted((x, y) => x - y));
  });
  it('one value edited: matched by content, nothing uncertain', async () => {
    const [a, b] = await Promise.all(
      [book(calc(BASE)), book(calc([4, 7, 3, 9, 5]))].map((file) => xlsxEngine.parse(file)),
    );
    expect(xlsxEngine.diff(a, b).sheets[0].rowMatching).toMatchObject({
      by: 'content',
      uncertain: [],
      keyNotUsed: null,
    });
  });
});

describe('inputs pasted one row up, the other side editing one of those rows', () => {
  it('S1: Main pastes the series up a row; the draft makes B4 =A4*3: a conflict naming both readings', async () => {
    const out = await merged(calc(BASE), calc(ROLLED), calc(BASE, { 4: 3 }));
    expect(out.conflicts).toHaveLength(1);
    expect(out.conflicts[0]).toMatch(/either .+ or .+; (the|this) draft changed row 4/i);
  });

  it('S2: the draft pastes the series up a row; Main makes B4 =A4*3: a conflict naming both readings', async () => {
    const out = await merged(calc(BASE), calc(BASE, { 4: 3 }), calc(ROLLED));
    expect(out.conflicts).toHaveLength(1);
    expect(out.conflicts[0]).toMatch(/either .+ or .+; Main changed row 4/i);
  });

  it('S3: Main pastes the inputs up a row; the draft retypes the rate on row 4: a conflict', async () => {
    // indistinguishable readings: every row is explained exactly either way, so the merge asks
    // (a question nobody needed is a minor; a silent wrong guess is a must)
    const flat = [0.1, 0.1, 0.1, 0.1, 0.1];
    const out = await merged(
      rated(BASE, flat),
      rated(ROLLED, flat),
      rated(BASE, [0.1, 0.1, 0.2, 0.1, 0.1]),
    );
    expect(out.conflicts).toHaveLength(1);
    expect(out.conflicts[0]).toMatch(/either .+ or .+; (the|this) draft changed row 4/i);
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
    expect(out.conflicts[0]).toMatch(/either .+ or .+; Main changed row 3/i);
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

  it('the draft sorts the rows; Main closes Carol: her edit goes with her row, not two readings', async () => {
    // every row the draft added is one it deleted, exactly: moved, so the edit follows it
    // (the fifteenth review, g03 O3; it was a moved-row conflict before)
    const out = await merged(
      [HEAD, ...PEOPLE],
      [HEAD, ...edit(PEOPLE, 2, 2, 'Closed')],
      [HEAD, ...PEOPLE.toReversed()],
    );
    expect(out.conflicts).toEqual([]);
    const carol = PEOPLE.toReversed().findIndex((row) => row[0] === 'Carol');
    expect(out.rows[carol + 1][2]).toBe('Closed');
    expect(out.rows.filter((row) => row[2] === 'Closed')).toHaveLength(1);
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

  // the option writes what it lists, with nothing asked after it (the fifteenth review, the guard)
  it("K2, records moved: Main's 250 goes with Bob to the draft's row 2, and nothing more is asked", async () => {
    const k2 = [
      [HEAD, ...PEOPLE],
      [HEAD, ...edit(PEOPLE, 1, 3, 250)],
      [HEAD, ...edit(edit(PEOPLE, 0, 0, 'Bob'), 1, 0, 'Alice')],
    ] as [Row[], Row[], Row[]];
    const [id] = (await merged(...k2)).ids;
    const out = await merged(...k2, { [id]: 'follow' });
    expect(out.conflicts).toEqual([]);
    expect(out.rows.slice(1, 3)).toEqual([
      ['Bob', 'North', 'Open', 250],
      ['Alice', 'South', 'Open', 200],
    ]);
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
          // the reading is asked, and nothing after it: where the edited row is the top one, which the
          // chosen reading deletes, that option says the edit goes with it (the fifteenth review)
          expect(out.conflicts[0]).toMatch(new RegExp(`either .+ or .+ changed row ${row}\\.$`));
          expect(out.conflicts.length).toBe(1);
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
      'Main dropped the first entry (row 2) and added one at the end (row 6): the draft’s B4 (=A4*3) goes to row 3, with its record (2 · 4)',
    );
    expect(labels.stay).toBe(
      'Main moved the Input values up a row: the draft’s B4 (=A4*3) stays on row 4, which now holds 9 · 18',
    );
  });

  // follow asks nothing after it: its label names no follow-on question (the fifteenth review, K2)
  it('K2: stay keeps 250 on row 3, now Alice; follow takes it to row 2 with Bob', async () => {
    const labels = await options(
      [HEAD, ...PEOPLE],
      [HEAD, ...edit(PEOPLE, 1, 3, 250)],
      [HEAD, ...edit(edit(PEOPLE, 0, 0, 'Bob'), 1, 0, 'Alice')],
    );
    expect(Object.keys(labels)).toEqual(['stay', 'follow']);
    expect(labels.stay).toBe(
      'This draft corrected the names in rows 2 and 3: Main’s D3 (250) stays on row 3, which now holds Alice · South · Open · 200',
    );
    expect(labels.follow).toBe(
      'This draft moved those records: Main’s D3 (250) goes to row 2, with its record (Bob · North · Open · 100)',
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
      // in Main's own row numbers (the fifteenth review)
      follow: [
        'Row 2: 7 · 14',
        'Row 3: 2 · =A3*3',
        'Row 4: 9 · 18',
        'Row 5: 5 · 10',
        'Row 6: 1 · 2',
      ],
      stay: ['Row 2: 7 · 14', 'Row 3: 2 · 4', 'Row 4: 9 · =A4*3', 'Row 5: 5 · 10', 'Row 6: 1 · 2'],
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
      stay: ['Row 2: Bob · North · Open · 100', 'Row 3: Alice · South · Open · 250'],
      follow: ['Row 2: Bob · North · Open · 250', 'Row 3: Alice · South · Open · 200'],
    });
  });
});

/**
 * Every option writes the lines it lists (the fifteenth review, the guard):
 * over generated blocks, one side rolls a column of inputs up a row or moves
 * names round (a swap or a rotation), and the other side types into some of
 * its rows or (Main reading, the draft deleting) deletes one. For every
 * conflict of two readings, each option decided alone writes, row for row,
 * what its lines say, under the row numbers they give, and asks nothing more.
 */
async function checkOptions(
  base: Row[],
  main: Row[],
  draft: Row[],
  deletes: number,
): Promise<number> {
  const files = [book(base), book(main), book(draft)];
  const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
  const conflicts = xlsxEngine.merge(b, m, d, {}).conflicts;
  let checked = 0;
  for (const conflict of conflicts.filter((c) => c.kind === 'row-reading'))
    for (const option of conflict.options) {
      const result = xlsxEngine.merge(b, m, d, { [conflict.id]: option.key });
      // nothing asked after the option, beyond what was asked before it
      expect(result.unresolved.map((c) => c.id).toSorted()).toEqual(
        conflicts
          .filter((c) => c.id !== conflict.id)
          .map((c) => c.id)
          .toSorted(),
      );
      const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
      const model = await xlsxEngine.parse(written.buffer);
      expect(result.selfCheck(model).ok, option.key).toBe(true);
      const sheet = model.sheets[0];
      const listed = (option.lines ?? []).filter((line) => !line.startsWith('…'));
      // the lines are the side's rows by its own numbers; in the written file they stand one after
      // another, from that number, less one where the other side deleted a row above them
      const sideRows = listed.map((line) => Number(/^Row (\d+):/.exec(line)?.[1]));
      const matches = (start: number): boolean =>
        listed.every((line, i) => {
          const parts = line.replace(/^Row \d+: /, '').split(' · ');
          const cells = Object.values(sheet.cells)
            .filter((c) => c.r === start + i && (c.formula !== undefined || (c.value ?? '') !== ''))
            .toSorted((x, y) => x.c - y.c);
          return (
            cells.length === parts.length && cells.every((c, k) => readings(c).includes(parts[k]))
          );
        });
      const first = sideRows[0];
      expect(
        matches(first) || (deletes > 0 && matches(first - 1)),
        `${option.key}: ${listed.join(' / ')}`,
      ).toBe(true);
      checked++;
    }
  return checked;
}

/** A written cell as a line shows it: its displayed value, or its formula where an edit landed. */
const readings = (c: { formula?: string; value?: unknown; text?: string } | undefined): string[] =>
  c === undefined
    ? []
    : [
        ...(c.formula === undefined ? [] : [`=${c.formula}`]),
        String(c.text ?? c.value ?? ''),
        String(c.value ?? ''),
      ];

describe('generated: each option writes the lines it lists', () => {
  const NAMES = ['Ada', 'Bea', 'Cy', 'Dee', 'Eli', 'Fay', 'Gus', 'Hal', 'Ivy', 'Jo'];

  it('rolled inputs and moved names, either side reading, cells typed or a row deleted', async () => {
    let checked = 0;
    await fc.assert(
      fc.asyncProperty(
        fc.integer({ min: 4, max: 8 }),
        fc.constantFrom('roll', 'swap', 'rotate'),
        fc.boolean(),
        fc.uniqueArray(fc.nat(7), { minLength: 1, maxLength: 3 }),
        fc.boolean(),
        async (n, shape, mainReads, at, deletes) => {
          const records: Row[] = Array.from({ length: n }, (_, i) => [
            NAMES[i],
            (i + 1) * 10 + (i % 3),
            'Open',
          ]);
          const head: Row = ['Name', 'Amount', 'Status'];
          const base = [head, ...records];
          let read: Row[];
          if (shape === 'roll') {
            // amounts pasted one row up beside names and statuses that stay
            const amounts = records.map((r) => r[1]);
            const rolled = [...amounts.slice(1), 999];
            read = [head, ...records.map((r, i) => [r[0], rolled[i], r[2]])];
          } else {
            const moved = shape === 'swap' ? [1, 0] : [1, 2, 0];
            read = [
              head,
              ...records.map((r, i) => (i < moved.length ? [records[moved[i]][0], r[1], r[2]] : r)),
            ];
          }
          // the other side types a status into some data rows, or deletes the first of them
          const rows = [...new Set(at.map((i) => i % n))];
          const other =
            deletes && mainReads
              ? base.filter((_, i) => i !== rows[0] + 1)
              : base.map((row, i) => (rows.includes(i - 1) ? [row[0], row[1], `Done${i}`] : row));
          checked += await checkOptions(
            base,
            mainReads ? read : other,
            mainReads ? other : read,
            deletes && mainReads ? 1 : 0,
          );
        },
      ),
      { numRuns: 60 },
    );
    // the generator reaches the conflicts it is about
    expect(checked).toBeGreaterThan(20);
  });
});

/** Inputs in A from row `start`, B = A times 2 (or the times given by row), as formulas. */
const block = (values: number[], start: number, times: Record<number, number> = {}): Row[] =>
  values.map((v, i): Row => {
    const t = times[start + i] ?? 2;
    return [v, { f: `A${start + i}*${t}`, v: v * t }];
  });
/** A merged sheet's rows as `shown` gives them, from rows built the same way. */
const want = (rows: Row[]): Array<Array<string | number>> =>
  rows.map((row) => row.map((v) => (typeof v === 'object' ? `=${v.f}` : v)));

/** Two blocks of inputs and calculations on one sheet (g02 A). */
const twoBlocks = (a: number[], b: number[], t: Record<number, number> = {}): Row[] => [
  ['Input', 'Calc'],
  ...block(a, 2, t),
  [],
  ['Input2', 'Calc2'],
  ...block(b, 9, t),
];

const titled = (rows: Row[]): Row[] => [
  ['Rolling window'],
  rows[0],
  ...rows.slice(1).map(([v], i): Row => [v, { f: `A${i + 3}*2`, v: (v as number) * 2 }]),
];

/** Inputs, rates and calculations from both, times a factor per row (g02 E1). */
const ratedCalc = (
  inputs: number[],
  rates: number[],
  times: Record<number, number> = {},
): Row[] => [
  ['Input', 'Rate', 'Calc'],
  ...inputs.map((v, i): Row => [
    v,
    rates[i],
    { f: `A${i + 2}*B${i + 2}*${times[i + 2] ?? 1}`, v: v * rates[i] * (times[i + 2] ?? 1) },
  ]),
];

describe('the fifteenth review’s cases', () => {
  // must 1: two blocks read two ways on one sheet, each decided by its own id
  it('g02 A: two rolled blocks on one sheet, each decided on its own', async () => {
    const [a, b] = [
      [4, 7, 2, 9, 5],
      [14, 17, 12, 19, 15],
    ];
    const [ra, rb] = [
      [7, 2, 9, 5, 1],
      [17, 12, 19, 15, 11],
    ];
    const versions = [
      twoBlocks(a, b),
      twoBlocks(ra, rb),
      twoBlocks(a, b, { 4: 3, 11: 3 }),
    ] as const;
    const { ids } = await merged(...versions);
    expect(ids).toEqual(['rowreading|S1|2|6|main|shift', 'rowreading|S1|9|13|main|shift']);
    // the first follows its record, the second stays on its row: each as decided
    const mixed = await merged(...versions, { [ids[0]]: 'follow', [ids[1]]: 'stay' });
    expect(mixed.conflicts).toEqual([]);
    expect(mixed.rows).toEqual(want(twoBlocks(ra, rb, { 3: 3, 11: 3 })).map(pad(2)));
    // both decided the other way: the second as much as the first (it was dropped: one reading per sheet)
    const both = await merged(...versions, { [ids[0]]: 'stay', [ids[1]]: 'stay' });
    expect(both.conflicts).toEqual([]);
    expect(both.rows).toEqual(want(twoBlocks(ra, rb, { 4: 3, 11: 3 })).map(pad(2)));
    const other = await merged(...versions, { [ids[0]]: 'stay', [ids[1]]: 'follow' });
    expect(other.rows).toEqual(want(twoBlocks(ra, rb, { 4: 3, 10: 3 })).map(pad(2)));
  });

  it('g02 J: two swaps on one sheet, each decided on its own, nothing asked after', async () => {
    const swapped = [
      ['Bob', 'North', 'Open', 100],
      ['Alice', 'South', 'Open', 200],
      PEOPLE[2],
      ['Erin', 'West', 'Open', 400],
      ['Dave', 'North', 'Open', 500],
    ];
    const versions = [
      [HEAD, ...PEOPLE],
      [HEAD, ...edit(edit(PEOPLE, 1, 3, 250), 4, 3, 555)],
      [HEAD, ...swapped],
    ] as [Row[], Row[], Row[]];
    const { ids } = await merged(...versions);
    expect(ids).toEqual(['rowreading|S1|2|3|branch|names', 'rowreading|S1|5|6|branch|names']);
    const out = await merged(...versions, { [ids[0]]: 'follow', [ids[1]]: 'stay' });
    expect(out.conflicts).toEqual([]);
    expect(out.rows.slice(1)).toEqual([
      ['Bob', 'North', 'Open', 250],
      ['Alice', 'South', 'Open', 200],
      ['Carol', 'East', 'Open', 300],
      ['Erin', 'West', 'Open', 400],
      ['Dave', 'North', 'Open', 555],
    ]);
  });

  // the guard: any change to a disputed row, rotations as swaps, options writing what they list
  it('g02 C: the other side deleting a disputed row is asked, and each option deletes the row it names', async () => {
    const versions = [
      [['Input', 'Calc'], ...block([4, 7, 2, 9, 5], 2)],
      [['Input', 'Calc'], ...block([7, 2, 9, 5, 1], 2)],
      [['Input', 'Calc'], ...block([4, 7, 9, 5], 2)],
    ] as [Row[], Row[], Row[]];
    const { ids } = await merged(...versions);
    expect(ids).toEqual(['rowreading|S1|2|6|main|shift']);
    const follow = await merged(...versions, { [ids[0]]: 'follow' });
    expect(follow.conflicts).toEqual([]);
    expect(follow.rows.slice(1).map((row) => row[0])).toEqual([7, 9, 5, 1]);
    const stay = await merged(...versions, { [ids[0]]: 'stay' });
    expect(stay.conflicts).toEqual([]);
    expect(stay.rows.slice(1).map((row) => row[0])).toEqual([7, 2, 5, 1]);
  });

  it('g02 I: three names rotated read as corrected or as the records moved round', async () => {
    const rotated = [
      ['Carol', 'North', 'Open', 100],
      ['Alice', 'South', 'Open', 200],
      ['Bob', 'East', 'Open', 300],
      ...PEOPLE.slice(3),
    ];
    const versions = [
      [HEAD, ...PEOPLE],
      [HEAD, ...edit(PEOPLE, 1, 3, 250)],
      [HEAD, ...rotated],
    ] as [Row[], Row[], Row[]];
    const { ids } = await merged(...versions);
    expect(ids).toEqual(['rowreading|S1|2|4|branch|names']);
    const stay = await merged(...versions, { [ids[0]]: 'stay' });
    expect(stay.rows.slice(1, 4).map((row) => row[3])).toEqual([100, 250, 300]);
    // Bob's 250 goes with Bob, now on row 4
    const follow = await merged(...versions, { [ids[0]]: 'follow' });
    expect(follow.conflicts).toEqual([]);
    expect(follow.rows.slice(1, 4)).toEqual([
      ['Carol', 'North', 'Open', 100],
      ['Alice', 'South', 'Open', 200],
      ['Bob', 'East', 'Open', 250],
    ]);
  });

  it('g04: lines and each side’s rows by that side’s own row numbers, where the draft inserted above', async () => {
    const zed: Row = ['Zed', 'East', 'Open', 50];
    const files = [
      book([HEAD, ...PEOPLE]),
      book([HEAD, ...edit(PEOPLE, 1, 3, 250)]),
      book([
        HEAD,
        zed,
        ['Bob', 'North', 'Open', 100],
        ['Alice', 'South', 'Open', 200],
        ...PEOPLE.slice(2),
      ]),
    ];
    const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
    const [conflict] = xlsxEngine.merge(b, m, d, {}).conflicts;
    expect(conflict.branch?.text).toBe('Bob · North · Open · 100\nAlice · South · Open · 200');
    expect(conflict.options.map((option) => [option.key, option.lines])).toEqual([
      ['stay', ['Row 3: Bob · North · Open · 100', 'Row 4: Alice · South · Open · 250']],
      ['follow', ['Row 3: Bob · North · Open · 250', 'Row 4: Alice · South · Open · 200']],
    ]);
    expect(conflict.options[0].label).toMatch(/stays on row 4, which now holds Alice/);
  });

  it('g05: both swapped rows edited on the other side: follow carries both edits, nothing asked after', async () => {
    const versions = [
      [HEAD, ...PEOPLE],
      [HEAD, ...edit(edit(PEOPLE, 0, 2, 'Closed'), 1, 2, 'Paid')],
      [HEAD, ...edit(edit(PEOPLE, 0, 0, 'Bob'), 1, 0, 'Alice')],
    ] as [Row[], Row[], Row[]];
    const { ids } = await merged(...versions);
    const follow = await merged(...versions, { [ids[0]]: 'follow' });
    expect(follow.conflicts).toEqual([]);
    expect(follow.rows.slice(1, 3)).toEqual([
      ['Bob', 'North', 'Paid', 100],
      ['Alice', 'South', 'Closed', 200],
    ]);
    // g05b: a decision for a follow-on question that is no longer asked changes nothing
    const withStale = await merged(...versions, { [ids[0]]: 'follow', 'row|S1|2': 'keep' });
    expect(withStale.rows).toEqual(follow.rows);
  });

  // g02 B: a title row inserted above the block, which then rolls: the roll is a stretch of its own
  it('g02 B: Main adds a title row and rolls; the draft edits a calculation: asked, in Main’s own rows', async () => {
    // indistinguishable readings: every row is explained exactly either way, so the merge asks
    // (a question nobody needed is a minor; a silent wrong guess is a must)
    const versions = [
      calc([4, 7, 2, 9, 5]),
      titled(calc([7, 2, 9, 5, 1])),
      calc([4, 7, 2, 9, 5], { 4: 3 }),
    ] as const;
    const asked = await merged(...versions);
    expect(asked.conflicts).toHaveLength(1);
    expect(asked.conflicts[0]).toBe(
      'Main either dropped the first entry (what was row 2) and added one at the end (row 7) or moved the Input values up a row; this draft changed row 4.',
    );
    const stay = await merged(...versions, { [asked.ids[0]]: 'stay' });
    expect(stay.rows[4]).toEqual([9, '=A5*3']);
    const follow = await merged(...versions, { [asked.ids[0]]: 'follow' });
    expect(follow.rows[3]).toEqual([2, '=A4*3']);
  });

  // g02 E1: Main rolls the inputs and retypes one rate: two columns changed, still asked
  it('g02 E1: Main rolls inputs and retypes a rate; the draft edits a calculation: asked', async () => {
    // indistinguishable readings: every row is explained exactly either way, so the merge asks
    // (a question nobody needed is a minor; a silent wrong guess is a must)
    const flat = [0.1, 0.1, 0.1, 0.1, 0.1];
    const asked = await merged(
      ratedCalc([4, 7, 2, 9, 5], flat),
      ratedCalc([7, 2, 9, 5, 1], [0.1, 0.1, 0.1, 0.1, 0.2]),
      ratedCalc([4, 7, 2, 9, 5], flat, { 4: 3 }),
    );
    expect(asked.conflicts).toHaveLength(1);
    // two columns changed read in place, so it says rows typed over
    expect(asked.conflicts[0]).toMatch(/or typed new values into rows 2–6;/);
  });

  // g03 O1: a ledger roll reads the same two ways as an input roll (S3), so it asks too
  it('g03 O1: Main drops the first entry and adds one; the draft recategorises one: asked, in ledger words', async () => {
    // indistinguishable readings: every row is explained exactly either way, so the merge asks
    // (a question nobody needed is a minor; a silent wrong guess is a must)
    const head: Row = ['Amount', 'Category', 'Tax'];
    const ledger = (amounts: number[], categories: Record<number, string> = {}): Row[] => [
      head,
      ...amounts.map((v, i): Row => [
        v,
        categories[i + 2] ?? 'Fees',
        { f: `A${i + 2}*0.2`, v: v * 0.2 },
      ]),
    ];
    const amounts = [120, 75, 310, 48, 99, 230];
    const rolled = [...amounts.slice(1), 64];
    const versions = [ledger(amounts), ledger(rolled), ledger(amounts, { 4: 'Travel' })] as const;
    const asked = await merged(...versions);
    expect(asked.conflicts).toEqual([
      'Main either dropped the first entry (row 2) and added one at the end (row 7) or moved the Amount values up a row; this draft changed row 4.',
    ]);
    // follow: Travel goes with 310, now on row 3
    const follow = await merged(...versions, { [asked.ids[0]]: 'follow' });
    expect(follow.rows).toEqual(want(ledger(rolled, { 3: 'Travel' })));
    const stay = await merged(...versions, { [asked.ids[0]]: 'stay' });
    expect(stay.rows).toEqual(want(ledger(rolled, { 4: 'Travel' })));
  });

  // g03 O3: a pure sort, every row the same row exactly: the move is the only close reading, so
  // nothing is asked, and Main's edit goes with its row
  it('g03 O3: the draft sorts rows; Main recategorises one; its edit goes with the row, unasked', async () => {
    const head: Row = ['Amount', 'Category', 'Tax'];
    const ledger = (amounts: number[], categories: Record<number, string> = {}): Row[] => [
      head,
      ...amounts.map((v, i): Row => [
        v,
        categories[i + 2] ?? 'Fees',
        { f: `A${i + 2}*0.2`, v: v * 0.2 },
      ]),
    ];
    const amounts = [120, 75, 310, 48, 99, 230];
    const sorted = amounts.toSorted((x, y) => x - y);
    const out = await merged(ledger(amounts), ledger(amounts, { 4: 'Travel' }), ledger(sorted));
    expect(out.conflicts).toEqual([]);
    expect(out.rows).toEqual(want(ledger(sorted, { [sorted.indexOf(310) + 2]: 'Travel' })));
  });
});

/** A row padded to the sheet's width with empty cells, as `merged` reads it. */
const pad =
  (width: number) =>
  (row: Array<string | number>): Array<string | number> => [
    ...row,
    ...Array.from({ length: Math.max(0, width - row.length) }, () => ''),
  ];
