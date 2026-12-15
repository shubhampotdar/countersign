/**
 * Which row is which record (the thirteenth review, B and C). Per block of
 * records, the key is a column whose values are unique and non-empty at the
 * starting point, number or text, chosen by how well it persists, not by
 * being the first text cell. Rows pair by key; a row whose key changed pairs
 * only with the row at its place, if no other row claims that key and the
 * rest of it is still that row's (a value repeated down its column says
 * nothing). A row never pairs with one whose key belongs to another row.
 */
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Value = string | number;
type Row = Value[];
const LETTERS = 'ABCDEFGHIJ';

function cell(at: string, value: Value | { f: string; v: number }): string {
  if (typeof value === 'number') return `<c r="${at}"><v>${value}</v></c>`;
  if (typeof value === 'string') return `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`;
  return `<c r="${at}"><f>${value.f}</f><v>${value.v}</v></c>`;
}

function sheetXml(rows: Row[]): string {
  const xml = rows.map(
    (row, r) =>
      `<row r="${r + 1}">${row.map((v, c) => cell(`${LETTERS[c]}${r + 1}`, v)).join('')}</row>`,
  );
  return worksheet(`<sheetData>${xml.join('')}</sheetData>`);
}

/** A workbook of the records on S1, and on S2 the given formulas (A1 a title). */
function book(rows: Row[], sum?: Array<[string, string, number]>): Buffer {
  const sheets = [sheetXml(rows)];
  if (sum) {
    const cells = [cell('A1', 'x'), ...sum.map(([at, f, v]) => cell(at, { f, v }))];
    sheets.push(worksheet(`<sheetData><row r="1">${cells.join('')}</row></sheetData>`));
  }
  return buildZip(workbookParts(sheets));
}

async function merged(base: Buffer, main: Buffer, draft: Buffer) {
  const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, {});
  if (result.conflicts.length)
    return {
      conflicts: result.conflicts.map((c) => c.description),
      rows: [] as Row[],
      sum: {} as Record<string, string | undefined>,
    };
  const written = await result.write({ base, main, branch: draft });
  const model = await xlsxEngine.parse(written.buffer);
  const sheet = model.sheets[0];
  const rows: Row[] = [];
  for (let r = 1; r <= sheet.rowCount; r++) {
    const row: Row = [];
    for (let c = 1; sheet.cells[`${r}:${c}`]; c++)
      row.push(sheet.cells[`${r}:${c}`].value as Value);
    rows.push(row);
  }
  const sum: Record<string, string | undefined> = {};
  for (const one of Object.values(model.sheets[1]?.cells ?? {}))
    if (one.formula) sum[`${LETTERS[one.c - 1]}${one.r}`] = one.formula;
  return {
    conflicts: [] as string[],
    rows,
    sum,
    check: result.selfCheck(model),
    lost: written.lost ?? [],
  };
}

const HEAD = ['Name', 'Region', 'Status', 'Amount'];
const PEOPLE: Row[] = [
  ['Alice', 'North', 'Open', 100],
  ['Bob', 'South', 'Open', 200],
  ['Carol', 'East', 'Open', 300],
  ['Dave', 'West', 'Open', 400],
  ['Erin', 'North', 'Open', 500],
];
const people = (over: Record<number, Row> = {}): Row[] => [
  HEAD,
  ...PEOPLE.map((row, i) => over[i] ?? row),
];

describe('a record relabelled by the draft while Main edits it (r01, r01b, r04)', () => {
  it.each<[string, Row]>([
    ['label and amount', ['Caroline', 'East', 'Open', 310]],
    ['label and region', ['Caroline', 'Central', 'Open', 300]],
    ['label only', ['Caroline', 'East', 'Open', 300]],
  ])('%s: one record, Main’s close on it, the reference to it kept', async (_, row) => {
    const sum: Array<[string, string, number]> = [['B1', 'S1!D4', 300]];
    const out = await merged(
      book(people(), sum),
      book(people({ 2: ['Carol', 'East', 'Closed', 300] }), sum),
      book(people({ 2: row }), sum),
    );
    expect(out.conflicts).toEqual([]);
    expect(out.rows).toEqual(people({ 2: [row[0], row[1], 'Closed', row[3]] }));
    expect(out.sum.B1).toBe('S1!D4');
    expect(out.check?.ok).toBe(true);
  });

  it('the comparison reads it as one record edited, not one replaced', async () => {
    const [b, d] = await Promise.all(
      [book(people()), book(people({ 2: ['Caroline', 'East', 'Open', 310] }))].map((f) =>
        xlsxEngine.parse(f),
      ),
    );
    const diff = xlsxEngine.diff(b, d);
    expect(diff.counts?.rowsDeleted ?? 0).toBe(0);
    expect(diff.counts?.rowsInserted ?? 0).toBe(0);
  });

  it('Main closes another record: the reference to the relabelled one still points at it', async () => {
    const sum: Array<[string, string, number]> = [['B1', 'S1!D4', 300]];
    const out = await merged(
      book(people(), sum),
      book(people({ 4: ['Erin', 'North', 'Closed', 500] }), sum),
      book(people({ 2: ['Caroline', 'East', 'Open', 310] }), sum),
    );
    expect(out.conflicts).toEqual([]);
    expect(out.rows).toEqual(
      people({ 2: ['Caroline', 'East', 'Open', 310], 4: ['Erin', 'North', 'Closed', 500] }),
    );
    expect(out.sum.B1).toBe('S1!D4');
  });

  it('Main adds a reference to the record the draft relabels (r04): it follows the record', async () => {
    const out = await merged(
      book(people(), []),
      book(people(), [['B1', 'S1!D4*2', 600]]),
      book(people({ 2: ['Caroline', 'East', 'Open', 310] }), []),
    );
    expect(out.conflicts).toEqual([]);
    expect(out.sum.B1).toBe('S1!D4*2');
    expect(out.lost).toEqual([]);
  });
});

const INVOICE = ['Invoice', 'Date', 'Status', 'Amount'];
const inv = (id: number, amount: number, status: Value = 'Open'): Row => [
  id,
  46000 + id - 1000,
  status,
  amount,
];

/** An invoice whose status is a code number. */
const coded = (id: number, amount: number, code = 0): Row => inv(id, amount, code);

describe('records keyed by number, a text column all alike (r02)', () => {
  const base = [inv(1001, 100), inv(1002, 200), inv(1003, 300), inv(1004, 400), inv(1005, 500)];
  const main = base.map((row) => (row[0] === 1003 ? inv(1003, 300, 'Closed') : row));
  it.each<[string, Row[]]>([
    [
      'deletes 1002, inserts 1009 after 1003',
      [inv(1001, 100), inv(1003, 300), inv(1009, 250), inv(1004, 400), inv(1005, 500)],
    ],
    [
      'deletes 1002, inserts 1009 after 1004',
      [inv(1001, 100), inv(1003, 300), inv(1004, 400), inv(1009, 250), inv(1005, 500)],
    ],
    [
      'inserts 1009 before 1003, deletes 1004',
      [inv(1001, 100), inv(1002, 200), inv(1009, 250), inv(1003, 300), inv(1005, 500)],
    ],
  ])('the draft %s: Main’s close lands on 1003', async (_, draft) => {
    const out = await merged(
      book([INVOICE, ...base]),
      book([INVOICE, ...main]),
      book([INVOICE, ...draft]),
    );
    expect(out.conflicts).toEqual([]);
    expect(out.rows).toEqual([
      INVOICE,
      ...draft.map((row) => (row[0] === 1003 ? inv(1003, 300, 'Closed') : row)),
    ]);
  });

  it('numbers only, the status a code: Main’s code lands on 1003', async () => {
    const base2 = [
      coded(1001, 100),
      coded(1002, 200),
      coded(1003, 300),
      coded(1004, 400),
      coded(1005, 500),
    ];
    const draft = [
      coded(1001, 100),
      coded(1003, 300),
      coded(1009, 250),
      coded(1004, 400),
      coded(1005, 500),
    ];
    const out = await merged(
      book([INVOICE, ...base2]),
      book([INVOICE, ...base2.map((row) => (row[0] === 1003 ? coded(1003, 300, 1) : row))]),
      book([INVOICE, ...draft]),
    );
    expect(out.conflicts).toEqual([]);
    expect(out.rows).toEqual([
      INVOICE,
      ...draft.map((row) => (row[0] === 1003 ? coded(1003, 300, 1) : row)),
    ]);
  });
});

/** A record with its id first and its name beside it. */
const withId = (id: number, name: string, amount: number, status = 'Open'): Row => [
  id,
  name,
  status,
  amount,
];

describe('a key that is not the first text column (r03)', () => {
  it('an id column, the names beside it: Main’s close lands on Carol', async () => {
    const H = ['ID', 'Name', 'Status', 'Amount'];
    const base = [
      withId(1, 'Alice', 100),
      withId(2, 'Bob', 200),
      withId(3, 'Carol', 300),
      withId(4, 'Dave', 400),
      withId(5, 'Erin', 500),
    ];
    const draft = [
      withId(1, 'Alice', 100),
      withId(3, 'Carol', 300),
      withId(9, 'Eve', 250),
      withId(4, 'Dave', 400),
      withId(5, 'Erin', 500),
    ];
    const out = await merged(
      book([H, ...base]),
      book([H, ...base.map((row) => (row[0] === 3 ? withId(3, 'Carol', 300, 'Closed') : row))]),
      book([H, ...draft]),
    );
    expect(out.conflicts).toEqual([]);
    expect(out.rows).toEqual([
      H,
      ...draft.map((row) => (row[0] === 3 ? withId(3, 'Carol', 300, 'Closed') : row)),
    ]);
  });

  it.each<[string, Value[]]>([
    ['text memos', ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun']],
    ['numeric memos', [1, 2, 3, 4, 5, 6]],
  ])(
    'journal lines, one account repeated, %s: Main’s amount lands on the third line',
    async (_, memo) => {
      const J = ['Account', 'Memo', 'Amount'];
      const line = (i: number, amount = 100 * (i + 1)): Row => ['Accrual', memo[i], amount];
      const base = [0, 1, 2, 3, 4].map((i) => line(i));
      const draft = [line(0), line(2), line(5, 250), line(3), line(4)];
      const out = await merged(
        book([J, ...base]),
        book([J, ...base.map((row, i) => (i === 2 ? line(2, 333) : row))]),
        book([J, ...draft]),
      );
      expect(out.conflicts).toEqual([]);
      expect(out.rows).toEqual([J, line(0), line(2, 333), line(5, 250), line(3), line(4)]);
    },
  );
});

// generated: blocks of records keyed by number, by date or by text, with text columns repeated down
// the block; Main closes records, the draft inserts, deletes, swaps, relabels and edits several
// cells of one record. Every close lands on its record, or the merge asks.
type KeyKind = 'number' | 'date' | 'text';
type Rec = { id: number; key: Value; group: string; status: string; amount: number; note: string };
type DraftOp =
  | { kind: 'insert'; at: number }
  | { kind: 'delete'; at: number }
  | { kind: 'swap'; at: number; with: number }
  | { kind: 'relabel'; at: number; amount: boolean }
  | { kind: 'edit'; at: number };

const NAMES = ['Alice', 'Bob', 'Carol', 'Dave', 'Erin', 'Frank', 'Gina', 'Hank', 'Ivy', 'Jack'];
const keyOf = (kind: KeyKind, i: number): Value =>
  kind === 'number'
    ? 1001 + i * 3
    : kind === 'date'
      ? 46000 + i * 7
      : NAMES[i % NAMES.length] + (i >= NAMES.length ? String(i) : '');
const rowOf = (rec: Rec): Row => [rec.key, rec.group, rec.status, rec.amount, rec.note];
const HEADS = ['Key', 'Group', 'Status', 'Amount', 'Note'];

const draftOp: fc.Arbitrary<DraftOp> = fc.oneof(
  fc.record({ kind: fc.constant('insert' as const), at: fc.nat(20) }),
  fc.record({ kind: fc.constant('delete' as const), at: fc.nat(20) }),
  fc.record({ kind: fc.constant('swap' as const), at: fc.nat(20), with: fc.nat(20) }),
  fc.record({ kind: fc.constant('relabel' as const), at: fc.nat(20), amount: fc.boolean() }),
  fc.record({ kind: fc.constant('edit' as const), at: fc.nat(20) }),
);

function drafted(kind: KeyKind, start: Rec[], ops: DraftOp[]): Rec[] {
  const out = start.map((rec) => ({ ...rec }));
  let fresh = 0;
  const changed = new Set<number>();
  for (const one of ops) {
    if (one.kind === 'insert') {
      const id = 100 + fresh++;
      const key = kind === 'text' ? `New${id}` : kind === 'number' ? 5000 + id : 47000 + id;
      out.splice(one.at % (out.length + 1), 0, {
        id,
        key,
        group: 'North',
        status: 'Open',
        amount: 7000 + id,
        note: 'n',
      });
    } else if (one.kind === 'delete' && out.length > 2) out.splice(one.at % out.length, 1);
    else if (one.kind === 'swap') {
      const [i, j] = [one.at % out.length, one.with % out.length];
      [out[i], out[j]] = [out[j], out[i]];
    } else if (one.kind === 'relabel' || one.kind === 'edit') {
      // one change to a record, so the record stays recognisable
      const rec = out[one.at % out.length];
      if (changed.has(rec.id)) continue;
      changed.add(rec.id);
      if (one.kind === 'relabel') {
        rec.key = typeof rec.key === 'string' ? `${rec.key}ine` : rec.key + 1;
        if (one.amount) rec.amount += 10;
      } else {
        rec.amount += 5;
        rec.group = rec.group === 'North' ? 'South' : 'North';
      }
    }
  }
  return out;
}

/** The flags sheet with row 1 (the header) as given: `null` drops its row element. */
function flags(header: Row | null): Buffer {
  const rows: Row[] = [
    ['Title', 'Date Format Tests'],
    ['Categories', 'Run only tests that have this category'],
    ['AllColors', 'True'],
  ];
  const body = rows.map(
    (row, r) =>
      `<row r="${r + 2}">${row.map((v, c) => cell(`${LETTERS[c]}${r + 2}`, v)).join('')}</row>`,
  );
  const first = header
    ? `<row r="1">${header.map((v, c) => cell(`${LETTERS[c]}1`, v)).join('')}</row>`
    : '';
  return buildZip(workbookParts([worksheet(`<sheetData>${first}${body.join('')}</sheetData>`)]));
}

describe('a keyed row emptied in place (the xlsx sweep, DateFormatTests “Flags”)', () => {
  it('is the same row cleared, not a row deleted and an empty one inserted', async () => {
    const [b, d] = await Promise.all(
      [flags(['Flag Name', 'Value']), flags(null)].map((f) => xlsxEngine.parse(f)),
    );
    const diff = xlsxEngine.diff(b, d);
    expect(diff.counts?.rowsDeleted ?? 0).toBe(0);
    expect(diff.counts?.rowsInserted ?? 0).toBe(0);
  });
});

describe('generated: records keyed by number, date or text, edited on both sides', () => {
  it('every close Main made lands on its record, or the merge asks; the draft’s edits arrive', async () => {
    let asked = 0;
    await fc.assert(
      fc.asyncProperty(
        fc.constantFrom<KeyKind>('number', 'date', 'text'),
        fc.integer({ min: 4, max: 10 }),
        fc.array(draftOp, { minLength: 1, maxLength: 4 }),
        fc.uniqueArray(fc.nat(9), { minLength: 1, maxLength: 3 }),
        async (kind, count, ops, closes) => {
          const base: Rec[] = Array.from({ length: count }, (_, i) => ({
            id: i,
            key: keyOf(kind, i),
            group: i % 2 ? 'South' : 'North',
            status: 'Open',
            amount: 100 * (i + 1),
            note: 'n',
          }));
          const closed = new Set(closes.map((i) => i % count));
          const main = base.map((rec) => (closed.has(rec.id) ? { ...rec, status: 'Closed' } : rec));
          const draft = drafted(kind, base, ops);
          const out = await merged(
            book([HEADS, ...base.map(rowOf)]),
            book([HEADS, ...main.map(rowOf)]),
            book([HEADS, ...draft.map(rowOf)]),
          );
          if (out.conflicts.length) {
            asked++;
            return;
          }
          const wanted = draft.map((rec) =>
            rowOf(closed.has(rec.id) ? { ...rec, status: 'Closed' } : rec),
          );
          expect(out.rows).toEqual([HEADS, ...wanted]);
        },
      ),
      { numRuns: 80 },
    );
    // the merge settles most of these itself
    expect(asked).toBeLessThan(40);
  }, 120_000);
});
