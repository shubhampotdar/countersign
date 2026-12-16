/**
 * Records that moved are not rows changed in place (the twelfth review, must
 * 1). A sheet of records, each named in its first column: one side deletes,
 * inserts, swaps or sorts them, the other edits one by its name. The edit
 * lands on the record it was made to, or the merge asks; it never lands on
 * the record that came to sit where it was.
 *
 * The row alignment reads a line inserted and one deleted a few rows apart
 * by position when every row between is still like its place's (align.ts
 * `unshifted`): a row of numbers that happened to equal its neighbour's is
 * not a record moved (side-changed.test.ts). A row whose text is another's
 * is another record, so it is never read that way.
 */
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Rec = { name: string; status: string; amount: number };
const HEADERS = ['Name', 'Region', 'Category', 'Status', 'Currency', 'Amount'];
const COLUMNS = 'ABCDEF';
const R = (name: string, amount: number, status = 'Open'): Rec => ({ name, status, amount });

const text = (at: string, value: string) =>
  `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`;

function book(records: Rec[]): Buffer {
  const rows = [
    `<row r="1">${HEADERS.map((header, i) => text(`${COLUMNS[i]}1`, header)).join('')}</row>`,
    ...records.map((rec, k) => {
      const r = k + 2;
      const cells = [rec.name, 'North', 'Fees', rec.status, 'USD'].map((value, i) =>
        text(`${COLUMNS[i]}${r}`, value),
      );
      return `<row r="${r}">${cells.join('')}<c r="F${r}"><v>${rec.amount}</v></c></row>`;
    }),
  ];
  return buildZip(workbookParts([worksheet(`<sheetData>${rows.join('')}</sheetData>`)]));
}

async function merged(base: Rec[], main: Rec[], draft: Rec[]) {
  const files = [book(base), book(main), book(draft)];
  const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, {});
  if (result.conflicts.length) return { conflicts: result.conflicts.length, records: [] };
  const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
  const sheet = (await xlsxEngine.parse(written.buffer)).sheets[0];
  const records: Array<[string, string]> = [];
  for (let r = 2; sheet.cells[`${r}:1`]; r++)
    records.push([String(sheet.cells[`${r}:1`].value), String(sheet.cells[`${r}:4`]?.value)]);
  return { conflicts: 0, records, check: result.selfCheck(await xlsxEngine.parse(written.buffer)) };
}

const closedIn = (records: Array<[string, string]>) =>
  records.filter(([, status]) => status === 'Closed').map(([name]) => name);

const FIVE = [R('Alice', 100), R('Bob', 200), R('Carol', 300), R('Dave', 400), R('Frank', 500)];
const SIX = [...FIVE, R('Gina', 600)];
const closing = (records: Rec[], name: string) =>
  records.map((rec) => (rec.name === name ? { ...rec, status: 'Closed' } : rec));

describe('Main closes Carol while the draft moves records', () => {
  it.each<[string, Rec[], Rec[]]>([
    [
      'deletes Bob, inserts Eve after Carol',
      FIVE,
      [FIVE[0], FIVE[2], R('Eve', 250), FIVE[3], FIVE[4]],
    ],
    [
      'deletes Bob, inserts Eve after Dave',
      FIVE,
      [FIVE[0], FIVE[2], FIVE[3], R('Eve', 250), FIVE[4]],
    ],
    [
      'inserts Eve before Carol, deletes Dave',
      FIVE,
      [FIVE[0], FIVE[1], R('Eve', 250), FIVE[2], FIVE[4]],
    ],
    ['swaps Bob and Carol', SIX, [SIX[0], SIX[2], SIX[1], ...SIX.slice(3)]],
    ['moves Gina to the top', SIX, [SIX[5], ...SIX.slice(0, 5)]],
    ['deletes Alice, appends Hank', SIX, [...SIX.slice(1), R('Hank', 700)]],
  ])('the draft %s: Carol is closed, no other record', async (_what, base, draft) => {
    const { conflicts, records, check } = await merged(base, closing(base, 'Carol'), draft);
    expect(conflicts).toBe(0);
    expect(records.map(([name]) => name)).toEqual(draft.map((rec) => rec.name));
    expect(closedIn(records)).toEqual(['Carol']);
    expect(check?.ok).toBe(true);
  });

  // a reversal is read as records deleted and added (no record kept its order); each added
  // record is a deleted one exactly, so the records moved and Carol's edit goes with hers (the
  // fifteenth review, g03 O3: it asked before), and no other is closed
  it('the draft sorts descending: Carol is closed, no other record, nothing asked', async () => {
    const { conflicts, records, check } = await merged(
      SIX,
      closing(SIX, 'Carol'),
      SIX.toReversed(),
    );
    expect(conflicts).toBe(0);
    expect(records.map(([name]) => name)).toEqual(SIX.toReversed().map((rec) => rec.name));
    expect(closedIn(records)).toEqual(['Carol']);
    expect(check?.ok).toBe(true);
  });

  it('the comparison of a delete and an insert two rows apart names a record deleted and one added', async () => {
    const [b, d] = await Promise.all(
      [book(FIVE), book([FIVE[0], FIVE[2], R('Eve', 250), FIVE[3], FIVE[4]])].map((file) =>
        xlsxEngine.parse(file),
      ),
    );
    const diff = xlsxEngine.diff(b, d);
    expect(diff.counts?.rowsDeleted).toBe(1);
    expect(diff.counts?.rowsInserted).toBe(1);
    expect(diff.counts?.input ?? 0).toBe(0);
  });
});

type Op =
  | { kind: 'insert'; at: number }
  | { kind: 'delete'; at: number }
  | { kind: 'swap'; at: number; with: number }
  | { kind: 'sort'; by: 'amount' | 'name'; descending: boolean };

const op: fc.Arbitrary<Op> = fc.oneof(
  fc.record({ kind: fc.constant('insert' as const), at: fc.nat(20) }),
  fc.record({ kind: fc.constant('delete' as const), at: fc.nat(20) }),
  fc.record({ kind: fc.constant('swap' as const), at: fc.nat(20), with: fc.nat(20) }),
  fc.record({
    kind: fc.constant('sort' as const),
    by: fc.constantFrom('amount' as const, 'name' as const),
    descending: fc.boolean(),
  }),
);

const NAMES = ['Alice', 'Bob', 'Carol', 'Dave', 'Erin', 'Frank', 'Gina', 'Hank', 'Ivy', 'Jack'];
const NEW_NAMES = ['Kim', 'Leo', 'Mia', 'Ned', 'Oda', 'Pat'];

function applied(start: Rec[], ops: Op[]): Rec[] {
  const out = [...start];
  let fresh = 0;
  for (const one of ops) {
    if (one.kind === 'insert' && fresh < NEW_NAMES.length)
      // amounts no base record holds (base amounts are hundreds): a new record with Jack's amount in
      // Jack's row would be Jack renamed, which the merge reads as a relabel (record-identity r04)
      out.splice(one.at % (out.length + 1), 0, R(NEW_NAMES[fresh], 1001 + 37 * fresh++));
    else if (one.kind === 'delete' && out.length > 2) out.splice(one.at % out.length, 1);
    else if (one.kind === 'swap') {
      const [i, j] = [one.at % out.length, one.with % out.length];
      [out[i], out[j]] = [out[j], out[i]];
    } else if (one.kind === 'sort') {
      out.sort((x, y) => (one.by === 'name' ? x.name.localeCompare(y.name) : x.amount - y.amount));
      if (one.descending) out.reverse();
    }
  }
  return out;
}

describe('generated: records moved on one side, edited by name on the other', () => {
  it('every edit lands on the record it was made to, or the merge asks', async () => {
    await fc.assert(
      fc.asyncProperty(
        fc.integer({ min: 4, max: 10 }),
        fc.array(op, { minLength: 1, maxLength: 4 }),
        fc.uniqueArray(fc.nat(9), { minLength: 1, maxLength: 3 }),
        async (count, ops, closes) => {
          const base = NAMES.slice(0, count).map((name, i) => R(name, 100 * (i + 1)));
          const toClose = [...new Set(closes.map((i) => base[i % count].name))];
          const main = toClose.reduce(closing, base);
          const draft = applied(base, ops);
          const { conflicts, records } = await merged(base, main, draft);
          if (conflicts) return;
          const kept = new Set(draft.map((rec) => rec.name));
          expect(closedIn(records).toSorted()).toEqual(
            toClose.filter((name) => kept.has(name)).toSorted(),
          );
          expect(records.map(([name]) => name).toSorted()).toEqual([...kept].toSorted());
        },
      ),
      { numRuns: 60 },
    );
  });
});
