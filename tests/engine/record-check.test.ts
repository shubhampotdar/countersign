/**
 * A second check that does not share the merge's pairing of rows (diff plan
 * E6, record-check.ts). The self-check holds the written file to the merge's
 * plan through the merge's own alignment, so an edit the alignment laid on
 * the wrong record passed it. Each record is now also found by its key in
 * each version, without any alignment, and held to what the three versions
 * give for that key.
 */
import { afterEach, describe, expect, it } from 'vitest';
import type { Resolutions } from '../../src/engine/types';
import { alignmentForTests } from '../../src/engine/xlsx/align';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { checkRecordsByKey } from '../../src/engine/xlsx/record-check';
import type { CellModel, SheetModel, WorkbookModel } from '../../src/engine/xlsx/types';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Rec = [name: string, region: string, amount: number];
const HEAD = ['Name', 'Region', 'Amount', 'Tax'];
const text = (at: string, value: string) =>
  `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`;

/** A sheet of records: a name, a region, an amount and a tax formula reading its own row. */
function book(records: Rec[]): Buffer {
  const rows = [
    `<row r="1">${HEAD.map((h, i) => text(`${'ABCD'[i]}1`, h)).join('')}</row>`,
    ...records.map(([name, region, amount], k) => {
      const r = k + 2;
      return `<row r="${r}">${text(`A${r}`, name)}${text(`B${r}`, region)}<c r="C${r}"><v>${amount}</v></c><c r="D${r}"><f>C${r}*0.2</f><v>${amount * 0.2}</v></c></row>`;
    }),
  ];
  return buildZip(workbookParts([worksheet(`<sheetData>${rows.join('')}</sheetData>`)]));
}

// Bob and Carol differ only by name: a pairing could take one for the other
const B: Rec[] = [
  ['Alice', 'North', 100],
  ['Bob', 'South', 200],
  ['Carol', 'South', 200],
  ['Dave', 'West', 400],
  ['Erin', 'North', 500],
];
const without = (recs: Rec[], name: string) => recs.filter((rec) => rec[0] !== name);
const edited = (recs: Rec[], name: string, amount: number) =>
  recs.map((rec): Rec => (rec[0] === name ? [rec[0], rec[1], amount] : rec));

async function merged(base: Rec[], main: Rec[], draft: Rec[], resolutions: Resolutions = {}) {
  const files = [book(base), book(main), book(draft)];
  const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, resolutions);
  const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
  const back = await xlsxEngine.parse(written.buffer);
  const sheet = back.sheets[0];
  const records: Rec[] = [];
  for (let r = 2; sheet.cells[`${r}:1`]; r++)
    records.push([
      String(sheet.cells[`${r}:1`].value),
      String(sheet.cells[`${r}:2`]?.value),
      Number(sheet.cells[`${r}:3`]?.value),
    ]);
  return { records, conflicts: result.conflicts, check: result.selfCheck(back) };
}

const BY_KEY = "without the merge's pairing of rows";

afterEach(() => {
  delete alignmentForTests.rows;
});

describe('an edit laid on the wrong record, by a wrong pairing the self-check shares', () => {
  it('Main deletes Bob, read as Bob renamed Carol: the draft’s edit of Bob lands on Carol, and only the record check says so', async () => {
    const main = without(B, 'Bob');
    const draft = edited(B, 'Bob', 250);
    // the forced wrong reading: Main's Carol is the starting point's Bob renamed, and Carol deleted
    alignmentForTests.rows = (sheetA: SheetModel, sheetB: SheetModel, rows) => {
      const fromBase =
        sheetA.cells['3:1']?.value === 'Bob' && sheetA.cells['4:1']?.value === 'Carol';
      const toMain = sheetB.cells['3:1']?.value === 'Carol' && sheetB.rowCount === main.length + 1;
      if (!fromBase || !toMain) return rows;
      return rows.map((pair) =>
        pair.a === 2 && pair.b === null
          ? { a: 2, b: 2, kind: 'similar' as const }
          : pair.a === 3 && pair.b === 2
            ? { a: 3, b: null, kind: 'deleted' as const }
            : pair,
      );
    };
    const out = await merged(B, main, draft);
    // the wrong reading is merged without a question: Bob gone, Carol carrying Bob's edit
    expect(out.conflicts).toEqual([]);
    expect(out.records).toEqual([
      ['Alice', 'North', 100],
      ['Carol', 'South', 250],
      ['Dave', 'West', 400],
      ['Erin', 'North', 500],
    ]);
    // the self-check, holding the file to the same pairing, finds nothing else
    expect(out.check.ok).toBe(false);
    expect(out.check.residue.every((line) => line.includes(BY_KEY))).toBe(true);
    expect(out.check.residue.join(' ')).toContain(
      'the record "Carol" holds 250 under "amount", where the three versions give 200 for it',
    );
  });

  it('without the forced reading the same merge asks about Bob, and both checks pass', async () => {
    const out = await merged(B, without(B, 'Bob'), edited(B, 'Bob', 250));
    expect(out.conflicts.map((one) => one.kind)).toEqual(['row-delete-edit']);
    for (const choice of ['delete', 'keep'] as const) {
      const decided = await merged(B, without(B, 'Bob'), edited(B, 'Bob', 250), {
        [out.conflicts[0].id]: choice,
      });
      expect(decided.check.residue).toEqual([]);
      expect(decided.records.find((rec) => rec[0] === 'Carol')).toEqual(['Carol', 'South', 200]);
    }
  });
});

/** A workbook of one sheet "S" from rows of constants (row 1 the header). */
function model(rows: Array<Array<string | number | null>>): WorkbookModel {
  const cells: Record<string, CellModel> = {};
  rows.forEach((row, i) =>
    row.forEach((value, j) => {
      if (value !== null) cells[`${i + 1}:${j + 1}`] = { r: i + 1, c: j + 1, value };
    }),
  );
  const sheet = {
    name: 'S',
    rowCount: rows.length,
    colCount: Math.max(...rows.map((row) => row.length)),
    cells,
  } as SheetModel;
  return { sheets: [sheet] } as unknown as WorkbookModel;
}

const H = ['ID', 'Name', 'Amount'];
const base = [H, ['a1', 'Ann', 1], ['b2', 'Ben', 2], ['c3', 'Cat', 3], ['d4', 'Dan', 4]];
const check = (m: typeof base, d: typeof base, w: typeof base) =>
  checkRecordsByKey(model(base), model(m), model(d), model(w), []);

describe('records held by key, with no alignment', () => {
  it('the three-way result, in any row order, passes', () => {
    const main = [H, ['b2', 'Ben', 20], ['a1', 'Ann', 1], ['c3', 'Cat', 3], ['d4', 'Dan', 4]];
    const draft = [H, ['a1', 'Ann', 1], ['b2', 'Ben', 2], ['c3', 'Cat', 3], ['e5', 'Eve', 5]];
    const w = [H, ['b2', 'Ben', 20], ['a1', 'Ann', 1], ['c3', 'Cat', 3], ['e5', 'Eve', 5]];
    expect(check(main, draft, w)).toEqual([]);
  });

  it('an edit on the wrong record, a deleted record kept, an added one lost, and a stray one are named', () => {
    const main = [H, ['a1', 'Ann', 1], ['b2', 'Ben', 20], ['c3', 'Cat', 3], ['d4', 'Dan', 4]];
    const draft = [H, ['a1', 'Ann', 1], ['b2', 'Ben', 2], ['c3', 'Cat', 3], ['e5', 'Eve', 5]];
    const w = [
      H,
      ['a1', 'Ann', 20],
      ['b2', 'Ben', 2],
      ['c3', 'Cat', 3],
      ['d4', 'Dan', 4],
      ['z9', 'Zed', 9],
    ];
    const [sentence] = check(main, draft, w);
    expect(sentence).toContain('Sheet "S", its records found by their "id"');
    expect(sentence).toContain(
      'the record "a1" holds 20 under "amount", where the three versions give 1 for it',
    );
    expect(sentence).toContain(
      'the record "b2" holds 2 under "amount", where the three versions give 20 for it',
    );
    expect(sentence).toContain(
      'the record "d4", deleted on the draft, is still in the merged file',
    );
    expect(sentence).toContain('the record "e5" is not in the merged file');
    expect(sentence).toContain(
      'the record "z9" is in the merged file, but in none of the three versions',
    );
  });

  it('a cell both sides changed may hold either side’s value (or the starting point’s), and nothing else', () => {
    const main = [H, ['a1', 'Ann', 10], ...base.slice(2)];
    const draft = [H, ['a1', 'Ann', 11], ...base.slice(2)];
    for (const kept of [10, 11, 1])
      expect(check(main, draft, [H, ['a1', 'Ann', kept], ...base.slice(2)])).toEqual([]);
    expect(check(main, draft, [H, ['a1', 'Ann', 12], ...base.slice(2)])).toHaveLength(1);
  });

  it('a record deleted on one side and edited on the other may be kept or gone', () => {
    const main = [H, ['a1', 'Ann', 1], ['c3', 'Cat', 3], ['d4', 'Dan', 4]];
    const draft = [H, ['a1', 'Ann', 1], ['b2', 'Ben', 22], ['c3', 'Cat', 3], ['d4', 'Dan', 4]];
    expect(check(main, draft, main)).toEqual([]);
    expect(check(main, draft, draft)).toEqual([]);
  });

  it('a key one side renamed, the rest of the record the same, is followed to its new key', () => {
    const main = [H, ['a1', 'Ann', 1], ['B-2', 'Ben', 2], ['c3', 'Cat', 3], ['d4', 'Dan', 4]];
    const draft = [H, ['a1', 'Ann', 1], ['b2', 'Ben', 7], ['c3', 'Cat', 3], ['d4', 'Dan', 4]];
    expect(
      check(main, draft, [
        H,
        ['a1', 'Ann', 1],
        ['B-2', 'Ben', 7],
        ['c3', 'Cat', 3],
        ['d4', 'Dan', 4],
      ]),
    ).toEqual([]);
    expect(
      check(main, draft, [
        H,
        ['a1', 'Ann', 1],
        ['B-2', 'Ben', 2],
        ['c3', 'Cat', 3],
        ['d4', 'Dan', 4],
      ]),
    ).toHaveLength(1);
  });

  it('a sheet with no column unique on every version is not checked by key', () => {
    const repeated = [H, ['a1', 'Ann', 1], ['a1', 'Ann', 1], ['c3', 'Cat', 3], ['d4', 'Ann', 4]];
    expect(
      checkRecordsByKey(model(repeated), model(repeated), model(repeated), model(base), []),
    ).toEqual([]);
  });

  it('a sheet where a decision chose a reading of rows is not checked by key', () => {
    const main = [H, ['a1', 'Ann', 1], ['b2', 'Ben', 20], ['c3', 'Cat', 3], ['d4', 'Dan', 4]];
    const reading = [{ kind: 'row-reading', sheet: 'S' }] as Parameters<
      typeof checkRecordsByKey
    >[4];
    expect(checkRecordsByKey(model(base), model(main), model(base), model(base), reading)).toEqual(
      [],
    );
    expect(checkRecordsByKey(model(base), model(main), model(base), model(base), [])).toHaveLength(
      1,
    );
  });
});

describe('unkeyed rows, names repeated (the seventeenth review, p04 case 34)', () => {
  // Main deletes Alice East, edits Alice North and moves Alice West to the end; the draft moves
  // Alice East to the end and edits it. A reading of Main's rows as typed over ('stay') took the
  // moved Alice West for Alice North edited: Alice West written twice, Alice North lost, and both
  // checks passed.
  const start: Rec[] = [
    ['Alice', 'West', 100],
    ['Bob', 'West', 200],
    ['Alice', 'East', 300],
    ['Alice', 'North', 400],
  ];
  const main: Rec[] = [
    ['Bob', 'West', 200],
    ['Alice', 'North', 493],
    ['Alice', 'West', 100],
  ];
  const draft: Rec[] = [
    ['Alice', 'West', 100],
    ['Bob', 'West', 200],
    ['Alice', 'North', 400],
    ['Alice', 'East', 5231],
  ];

  it('a reading that takes a moved record for another row is not offered; each record is written once', async () => {
    const asked = await merged(start, main, draft);
    expect(asked.conflicts.map((c) => c.kind)).toEqual(['row-delete-edit']);
    for (const pick of ['keep', 'delete']) {
      const id = asked.conflicts[0].id;
      const out = await merged(start, main, draft, { [id]: pick });
      expect(out.check.residue, pick).toEqual([]);
      expect(out.records.toSorted(), pick).toEqual(
        [
          ['Bob', 'West', 200],
          ['Alice', 'North', 493],
          ['Alice', 'West', 100],
          ...(pick === 'keep' ? [['Alice', 'East', 5231] as Rec] : []),
        ].toSorted(),
      );
    }
  });

  it('on a sheet a reading was decided for, a record written twice is still named', () => {
    const N = ['Name', 'Region', 'Amount'];
    const b = [
      N,
      ['Ann', 'West', 15],
      ['Ben', 'West', 25],
      ['Ann', 'East', 35],
      ['Ann', 'North', 45],
    ];
    const m = [N, ['Ben', 'West', 25], ['Ann', 'North', 445], ['Ann', 'West', 15]];
    const d = [
      N,
      ['Ann', 'West', 15],
      ['Ben', 'West', 25],
      ['Ann', 'North', 45],
      ['Ann', 'East', 95],
    ];
    const w = [
      N,
      ['Ann', 'West', 15],
      ['Ben', 'West', 25],
      ['Ann', 'West', 15],
      ['Ann', 'East', 95],
    ];
    const reading = [{ kind: 'row-reading', sheet: 'S' }] as Parameters<
      typeof checkRecordsByKey
    >[4];
    const [sentence] = checkRecordsByKey(model(b), model(m), model(d), model(w), reading);
    expect(sentence).toContain('found by their "amount"');
    expect(sentence).toContain('the record 15 is in the merged file twice');
    // the right merge passes
    const right = [
      N,
      ['Ben', 'West', 25],
      ['Ann', 'North', 445],
      ['Ann', 'West', 15],
      ['Ann', 'East', 95],
    ];
    expect(checkRecordsByKey(model(b), model(m), model(d), model(right), reading)).toEqual([]);
  });
});

/** A sheet like the server's long-text merge: every third cell is the side's own text. */
const textBook = (side: string): Buffer => {
  const rows: string[] = [];
  for (let r = 1; r <= 8; r++) {
    const cells: string[] = [];
    for (let c = 1; c <= 20; c++) {
      const i = (r - 1) * 20 + (c - 1);
      const at = `${String.fromCharCode(64 + c)}${r}`;
      cells.push(text(at, i % 3 === 0 ? `${side}-side ${'x'.repeat(40)}` : `b${i}`));
    }
    rows.push(`<row r="${r}">${cells.join('')}</row>`);
  }
  return buildZip(workbookParts([worksheet(`<sheetData>${rows.join('')}</sheetData>`)]));
};
describe('a sheet keyed by no one column, every third cell rewritten on both sides (Track A, 17 December)', () => {
  // the server's long-text merge: a pair of columns taken as the key read each record whose first
  // key cell both sides rewrote as lost, and refused the decided merge

  it('a merge decided every way passes the check', async () => {
    const files = ['base', 'main', 'draft'].map(textBook);
    const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
    const asked = xlsxEngine.merge(b, m, d, {});
    expect(asked.conflicts.length).toBeGreaterThan(0);
    for (const pick of ['branch', 'main']) {
      const resolutions = Object.fromEntries(
        asked.conflicts.map((c) => [
          c.id,
          (c.options?.find((o) => o.key === pick) ?? c.options?.[0])?.key ?? pick,
        ]),
      );
      const result = xlsxEngine.merge(b, m, d, resolutions);
      const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
      const back = await xlsxEngine.parse(written.buffer);
      expect(result.selfCheck(back).residue, pick).toEqual([]);
    }
  });
});

describe('a kept record whose only unique cell one side edited (the nineteenth review, should 3)', () => {
  // the amount is the only column no two records share: Main deletes Alice South 300 and adds
  // Alice North and Carol, which look enough like it that the check cannot follow it; the draft
  // edits its amount to 312. Kept, it is the draft's record, not one "in none of the three versions".
  const start: Rec[] = [
    ['Bob', 'East', 100],
    ['Alice', 'South', 200],
    ['Alice', 'South', 300],
    ['Bob', 'North', 400],
  ];
  const main: Rec[] = [
    ['Bob', 'East', 100],
    ['Alice', 'South', 200],
    ['Bob', 'North', 400],
    ['Alice', 'North', 5042],
    ['Carol', 'East', 5049],
  ];
  const draft: Rec[] = [
    ['Bob', 'East', 100],
    ['Alice', 'South', 200],
    ['Alice', 'South', 312],
    ['Bob', 'North', 400],
  ];

  it.each(['keep', 'delete'])(
    'decided “%s”, the merged file passes both checks',
    async (choice) => {
      const asked = await merged(start, main, draft);
      const conflict = asked.conflicts.find((one) => one.kind === 'row-delete-edit');
      expect(conflict).toBeDefined();
      const out = await merged(start, main, draft, { [conflict?.id ?? '']: choice });
      expect(out.check.residue).toEqual([]);
      expect(out.records.some(([, , amount]) => amount === 312)).toBe(choice === 'keep');
      expect(out.records.filter(([, , amount]) => amount === 300)).toEqual([]);
    },
  );
});

describe('a key the versions themselves give two records (the twenty-second review, should 4)', () => {
  // Main sets Ben's ID to x9 and the draft sets Cat's to x9: both records are kept, as they should be
  const main = [H, ['a1', 'Ann', 1], ['x9', 'Ben', 2], ['c3', 'Cat', 3], ['d4', 'Dan', 4]];
  const draft = [H, ['a1', 'Ann', 1], ['b2', 'Ben', 2], ['x9', 'Cat', 3], ['d4', 'Dan', 4]];

  it('each side setting a different record to the same key: both kept, no fault', () => {
    const w = [H, ['a1', 'Ann', 1], ['x9', 'Ben', 2], ['x9', 'Cat', 3], ['d4', 'Dan', 4]];
    expect(check(main, draft, w)).toEqual([]);
  });

  it('a record added under the key the other side gave an existing one: both kept, no fault', () => {
    const added = [
      H,
      ['a1', 'Ann', 1],
      ['b2', 'Ben', 2],
      ['c3', 'Cat', 3],
      ['d4', 'Dan', 4],
      ['x9', 'Zoe', 9],
    ];
    const w = [
      H,
      ['a1', 'Ann', 1],
      ['x9', 'Ben', 2],
      ['c3', 'Cat', 3],
      ['d4', 'Dan', 4],
      ['x9', 'Zoe', 9],
    ];
    expect(check(main, added, w)).toEqual([]);
  });

  it('the key written more often than the versions give it is still named', () => {
    const w = [
      H,
      ['a1', 'Ann', 1],
      ['x9', 'Ben', 2],
      ['x9', 'Cat', 3],
      ['x9', 'Ben', 2],
      ['d4', 'Dan', 4],
    ];
    const [sentence] = check(main, draft, w);
    expect(sentence).toContain('the record "x9" is in the merged file twice');
  });

  it('one side making two records alike, the other not, is still named when written twice', () => {
    const w = [
      H,
      ['a1', 'Ann', 1],
      ['b2', 'Ben', 2],
      ['c3', 'Cat', 3],
      ['c3', 'Cat', 3],
      ['d4', 'Dan', 4],
    ];
    const [sentence] = check(main, draft, w);
    expect(sentence).toContain('in the merged file twice');
  });
});
