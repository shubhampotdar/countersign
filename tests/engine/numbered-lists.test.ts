/**
 * A numbered list ("No." 1..n, the everyday schedule): the numbers say where
 * a row stands, renumbered when rows come and go, not which record it is (the
 * fourteenth review, must). Until then "No." could be chosen as the key: an
 * item inserted at the top and the list renumbered put Main's close of Carol
 * on Bob, silently, and the comparison read "10 cells changed, 1 row added".
 */
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Value = string | number;
type Row = Value[];
const LETTERS = 'ABCDEFGHIJ';

const cell = (at: string, value: Value): string =>
  typeof value === 'number'
    ? `<c r="${at}"><v>${value}</v></c>`
    : `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`;

function book(rows: Row[]): Buffer {
  const xml = rows.map(
    (row, r) =>
      `<row r="${r + 1}">${row.map((v, c) => cell(`${LETTERS[c]}${r + 1}`, v)).join('')}</row>`,
  );
  return buildZip(workbookParts([worksheet(`<sheetData>${xml.join('')}</sheetData>`)]));
}

async function merged(
  base: Row[],
  main: Row[],
  draft: Row[],
): Promise<{ conflicts: string[]; rows: Row[] }> {
  const files = [book(base), book(main), book(draft)];
  const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, {});
  if (result.conflicts.length)
    return { conflicts: result.conflicts.map((c) => c.description), rows: [] };
  const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
  const model = await xlsxEngine.parse(written.buffer);
  expect(result.selfCheck(model).ok).toBe(true);
  expect(written.lost ?? []).toEqual([]);
  const sheet = model.sheets[0];
  const rows: Row[] = [];
  for (let r = 1; r <= sheet.rowCount; r++) {
    const row: Row = [];
    for (let c = 1; sheet.cells[`${r}:${c}`]; c++)
      row.push(sheet.cells[`${r}:${c}`].value as Value);
    rows.push(row);
  }
  return { conflicts: [], rows };
}

type Rec = [string, string, number];
const HEAD = ['No.', 'Name', 'Status', 'Amount'];
const RECS: Rec[] = [
  ['Alice', 'Open', 100],
  ['Bob', 'Open', 200],
  ['Carol', 'Open', 300],
  ['Dave', 'Open', 400],
  ['Erin', 'Open', 500],
];
const ZED: Rec = ['Zed', 'Open', 50];
const numbered = (recs: Rec[], head: Row = HEAD): Row[] => [
  head,
  ...recs.map((rec, i) => [i + 1, ...rec]),
];
const closed = (recs: Rec[], name: string): Rec[] =>
  recs.map((rec) => (rec[0] === name ? [rec[0], 'Closed', rec[2]] : rec));
const amount = (recs: Rec[], name: string, value: number): Rec[] =>
  recs.map((rec) => (rec[0] === name ? [rec[0], rec[1], value] : rec));

describe('a numbered list renumbered on one side, a record edited on the other (k02, k07, n01)', () => {
  it.each<[string, Rec[], Rec[], string]>([
    ['N1 the draft inserts Zed at the top; Main closes Carol', RECS, [ZED, ...RECS], 'Carol'],
    [
      'N2 the draft inserts Zed before Carol; Main closes Carol',
      RECS,
      [RECS[0], RECS[1], ZED, ...RECS.slice(2)],
      'Carol',
    ],
    ['N3 the draft deletes Bob; Main closes Dave', RECS, [RECS[0], ...RECS.slice(2)], 'Dave'],
    [
      'M1 the draft moves Carol to the top; Main closes Bob',
      RECS,
      [RECS[2], RECS[0], RECS[1], RECS[3], RECS[4]],
      'Bob',
    ],
    [
      'M2 the draft moves Carol to the end; Main closes Dave',
      RECS,
      [RECS[0], RECS[1], RECS[3], RECS[4], RECS[2]],
      'Dave',
    ],
  ])('%s: the close lands on its record', async (_, base, draft, name) => {
    const out = await merged(numbered(base), numbered(closed(base, name)), numbered(draft));
    expect(out.conflicts).toEqual([]);
    expect(out.rows).toEqual(numbered(closed(draft, name)));
  });

  it('N4 Main inserts Zed at the top and renumbers; the draft edits Carol’s amount: no conflict', async () => {
    const draft = amount(RECS, 'Carol', 333);
    const out = await merged(numbered(RECS), numbered([ZED, ...RECS]), numbered(draft));
    expect(out.conflicts).toEqual([]);
    expect(out.rows).toEqual(numbered([ZED, ...draft]));
  });

  it('N5 [No., Name, Amount]: the draft inserts at the top; Main edits Carol’s amount: no conflict', async () => {
    const head = ['No.', 'Name', 'Amount'];
    const two = (recs: Rec[]): Row[] =>
      numbered(recs, head).map((row, i) => (i ? [row[0], row[1], row[3]] : row));
    const main = amount(RECS, 'Carol', 333);
    const out = await merged(two(RECS), two(main), two([ZED, ...RECS]));
    expect(out.conflicts).toEqual([]);
    expect(out.rows).toEqual(two([ZED, ...main]));
  });

  it('the comparison reads an insert at the top as one row added, not every row changed', async () => {
    const [b, d] = await Promise.all(
      [book(numbered(RECS)), book(numbered([ZED, ...RECS]))].map((f) => xlsxEngine.parse(f)),
    );
    const diff = xlsxEngine.diff(b, d);
    expect(diff.counts?.rowsInserted ?? 0).toBe(1);
    expect(diff.counts?.rowsDeleted ?? 0).toBe(0);
  });
});

type ListOp =
  | { kind: 'insert'; at: number }
  | { kind: 'delete'; at: number }
  | { kind: 'move'; from: number; to: number }
  | { kind: 'sort' };

const listOp: fc.Arbitrary<ListOp> = fc.oneof(
  fc.record({ kind: fc.constant('insert' as const), at: fc.nat(20) }),
  fc.record({ kind: fc.constant('delete' as const), at: fc.nat(20) }),
  fc.record({ kind: fc.constant('move' as const), from: fc.nat(20), to: fc.nat(20) }),
  fc.record({ kind: fc.constant('sort' as const) }),
);

/** The records a reordering deleted or moved: gone, or out of the longest run still in order. */
function displaced(start: Rec[], end: Rec[]): Set<string> {
  const at = new Map(start.map((rec, i) => [rec[0], i]));
  const kept = end.map((rec) => at.get(rec[0])).filter((i): i is number => i !== undefined);
  // the longest increasing run of the kept records' old places
  const best: number[][] = [];
  for (const i of kept) {
    let longest: number[] = [];
    for (const run of best)
      if ((run.at(-1) ?? -1) < i && run.length > longest.length) longest = run;
    best.push([...longest, i]);
  }
  const inOrder = new Set(best.reduce<number[]>((x, y) => (y.length > x.length ? y : x), []));
  return new Set(start.filter((_, i) => !inOrder.has(i)).map((rec) => rec[0]));
}

const NAMES = ['Alice', 'Bob', 'Carol', 'Dave', 'Erin', 'Frank', 'Gina', 'Hank', 'Ivy', 'Jack'];

function reordered(start: Rec[], ops: ListOp[]): Rec[] {
  const out = [...start];
  let fresh = 0;
  for (const one of ops) {
    if (one.kind === 'insert')
      out.splice(one.at % (out.length + 1), 0, [`New${fresh}`, 'Open', 7000 + fresh++]);
    else if (one.kind === 'delete' && out.length > 3) out.splice(one.at % out.length, 1);
    else if (one.kind === 'move') {
      const [rec] = out.splice(one.from % out.length, 1);
      out.splice(one.to % (out.length + 1), 0, rec);
    } else if (one.kind === 'sort') out.sort((x, y) => y[2] - x[2]);
  }
  return out;
}

describe('generated: numbered lists reordered and renumbered on either side', () => {
  it('every close lands on its record; the merge asks only where a closed record was deleted or moved', async () => {
    let asked = 0;
    await fc.assert(
      fc.asyncProperty(
        fc.integer({ min: 4, max: 10 }),
        fc.array(listOp, { minLength: 1, maxLength: 3 }),
        fc.uniqueArray(fc.nat(9), { minLength: 1, maxLength: 3 }),
        fc.boolean(),
        async (count, ops, closes, mainReorders) => {
          const base: Rec[] = Array.from({ length: count }, (_, i) => [
            NAMES[i],
            'Open',
            100 * (i + 1),
          ]);
          const names = new Set(closes.map((i) => NAMES[i % count]));
          const close = (recs: Rec[]): Rec[] =>
            recs.map((rec) => (names.has(rec[0]) ? [rec[0], 'Closed', rec[2]] : rec));
          const moved = reordered(base, ops);
          const [main, draft] = mainReorders ? [moved, close(base)] : [close(base), moved];
          const out = await merged(numbered(base), numbered(main), numbered(draft));
          // moves are a deletion and an insertion: a closed record deleted or moved is the merge's to ask
          const gone = displaced(base, moved);
          const justified = [...names].some((name) => gone.has(name));
          if (out.conflicts.length) {
            asked++;
            expect(justified, out.conflicts.join(' ')).toBe(true);
            return;
          }
          expect(out.rows).toEqual(numbered(close(moved)));
        },
      ),
      { numRuns: 80 },
    );
    expect(asked).toBeLessThan(80);
  }, 120_000);
});

describe('an id column 1..n with a record deleted is ids, not a numbering (the bar, merge-budget)', () => {
  it('the draft deletes a record and renames every other; Main edits every other id: all arrive', async () => {
    const count = 20;
    const rows = (side: 'base' | 'main' | 'draft'): Row[] => {
      // no other column to tell the pairings apart: the bar's formula reads the same in every row
      const out: Row[] = [['Text', 'Id']];
      for (let id = 1; id <= count; id++) {
        if (side === 'draft' && id === 7) continue;
        const value = side === 'main' && id % 2 === 0 ? id * 3 + 1 : id;
        out.push([(side === 'draft' && id % 2 === 0 ? 'd' : 'r') + id, value]);
      }
      return out;
    };
    const out = await merged(rows('base'), rows('main'), rows('draft'));
    expect(out.conflicts).toEqual([]);
    // the draft's rows, each with Main's id
    const main = new Map(
      rows('main')
        .slice(1)
        .map((row) => [String(row[0]).slice(1), row]),
    );
    expect(out.rows).toEqual(
      rows('draft').map((row, i) => {
        if (i === 0) return row;
        const theirs = main.get(String(row[0]).slice(1)) as Row;
        return [row[0], theirs[1]];
      }),
    );
  });
});
