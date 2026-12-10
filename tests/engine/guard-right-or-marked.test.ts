/**
 * The guard of review 8: every formula template × every operation, as an
 * edit and through a merge, comes out right or marked. Right is what Excel
 * computes, by an oracle written here apart from the engine; marked is kept
 * at Excel's old value and named as not recalculated. Never a wrong value
 * unmarked.
 *
 * The inputs are S1!A1:A5 (1 to 5, A4 the formula =2*2) and S1!B1:B5 (10 to
 * 50); each template is
 * a formula on sheet S2 reading them, so rows inserted or deleted on S1 move
 * what the formulas read and not the formulas. Through a merge, Main changes
 * B5 to 60 and the draft makes the operation.
 */
import { describe, expect, it } from 'vitest';
import { parseA1 } from '../../src/engine/xlsx/a1';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import type { CellValue } from '../../src/engine/xlsx/types';
import { applyEditsDetailed, type CellEdit } from '../../src/engine/xlsx/write';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Value = number | string | boolean | null | { error: string };

/** The inputs by row as they stand, and where the original rows went. */
interface State {
  A: Map<number, Value>;
  B: Map<number, Value>;
  /** the formulas of column A, by row (their text, without =) */
  F: Map<number, string>;
  /** the rows the templates' ranges cover now */
  lo: number;
  hi: number;
  /** an original row's row now, or 0 when it was deleted */
  at: (row: number) => number;
}

const START: State = {
  A: new Map([1, 2, 3, 4, 5].map((r) => [r, r])),
  B: new Map([1, 2, 3, 4, 5].map((r) => [r, r * 10])),
  F: new Map([[4, '2*2']]),
  lo: 1,
  hi: 5,
  at: (row) => row,
};

const REF = { error: '#REF!' };
const VALUE = { error: '#VALUE!' };
const isError = (v: Value): v is { error: string } => typeof v === 'object' && v !== null;

/** What Excel's arithmetic makes of a value: a blank is 0, text is #VALUE!. */
function arith(v: Value): number | { error: string } {
  if (v === null) return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (isError(v)) return v;
  const n = Number(v);
  return v.trim() !== '' && !Number.isNaN(n) ? n : VALUE;
}

/** Excel's v > n: text is greater than any number, a blank is 0. */
const greater = (v: Value, n: number): boolean =>
  typeof v === 'string' ? true : typeof v === 'number' ? v > n : false;

const numbers = (values: Value[]): number[] =>
  values.filter((v): v is number => typeof v === 'number');

const sum = (values: Value[]) => numbers(values).reduce((s, n) => s + n, 0);
const binary = (a: Value, b: Value, op: (x: number, y: number) => Value): Value => {
  const [x, y] = [arith(a), arith(b)];
  if (isError(x)) return x;
  if (isError(y)) return y;
  return op(x, y);
};

function oracleOf(state: State) {
  const column = (map: Map<number, Value>) =>
    Array.from({ length: state.hi - state.lo + 1 }, (_, i) => map.get(state.lo + i) ?? null);
  const A = column(state.A);
  const B = column(state.B);
  /** an original single-cell reference's value now */
  const ref = (map: Map<number, Value>, row: number): Value => {
    const now = state.at(row);
    return now ? (map.get(now) ?? null) : REF;
  };
  /** what an original reference to column A says of the cell's kind: its formula, none, or #REF! */
  const formulaAt = (row: number): string | null | { error: string } => {
    const now = state.at(row);
    return now ? (state.F.get(now) ?? null) : REF;
  };
  return { A, B, ref, sum, binary, state, formulaAt };
}

type Oracle = ReturnType<typeof oracleOf>;

/** The B value beside the last number of A (LOOKUP of a value above them all), or #N/A. */
const lastNumberBeside = (o: Oracle): Value => {
  const i = o.A.findLastIndex((a) => typeof a === 'number');
  return i < 0 ? { error: '#N/A' } : (o.B[i] ?? 0);
};

/** `excel` given the template's own row on S2, for ROW(). */
const TEMPLATES: Array<[formula: string, excel: (o: Oracle, row: number) => Value]> = [
  ['SUM(S1!A1:A5)', (o) => o.sum(o.A)],
  [
    'S1!A1*S1!B1+S1!A2',
    (o) =>
      o.binary(
        o.binary(o.ref(o.state.A, 1), o.ref(o.state.B, 1), (x, y) => x * y),
        o.ref(o.state.A, 2),
        (x, y) => x + y,
      ),
  ],
  [
    'SUMPRODUCT((S1!A1:A5>2)*S1!B1:B5)',
    (o) => o.A.reduce<number>((s, a, i) => s + (greater(a, 2) ? (arith(o.B[i]) as number) : 0), 0),
  ],
  [
    'SUMPRODUCT(S1!A1:A5,S1!B1:B5)',
    (o) =>
      o.A.reduce<number>(
        (s, a, i) =>
          s + (typeof a === 'number' && typeof o.B[i] === 'number' ? a * (o.B[i] as number) : 0),
        0,
      ),
  ],
  ['SUM(INDEX(S1!A1:B5,0,2))', (o) => o.sum(o.B)],
  ['SUM(CHOOSE(2,S1!A1:A5,S1!B1:B5))', (o) => o.sum(o.B)],
  [
    'VLOOKUP(3,S1!A1:B5,2,FALSE)',
    (o) => {
      const i = o.A.indexOf(3);
      return i < 0 ? { error: '#N/A' } : o.B[i];
    },
  ],
  [
    'INDEX(S1!B1:B5,MATCH(4,S1!A1:A5,0))',
    (o) => {
      const i = o.A.indexOf(4);
      return i < 0 ? { error: '#N/A' } : o.B[i];
    },
  ],
  [
    'SUMIF(S1!A1:A5,">2",S1!B1:B5)',
    (o) =>
      o.A.reduce<number>(
        (s, a, i) =>
          s +
          (typeof a === 'number' && a > 2 && typeof o.B[i] === 'number' ? (o.B[i] as number) : 0),
        0,
      ),
  ],
  ['COUNTIF(S1!A1:A5,">2")', (o) => numbers(o.A).filter((a) => a > 2).length],
  [
    'AVERAGE(S1!A1:A5)',
    (o) => {
      const n = numbers(o.A);
      return n.length ? o.sum(n) / n.length : { error: '#DIV/0!' };
    },
  ],
  [
    'MAX(S1!A1:A5)-MIN(S1!A1:A5)',
    (o) => {
      const n = numbers(o.A);
      return n.length ? Math.max(...n) - Math.min(...n) : 0;
    },
  ],
  [
    'MEDIAN(S1!A1:A5)',
    (o) => {
      const n = numbers(o.A).toSorted((a, b) => a - b);
      if (!n.length) return { error: '#NUM!' };
      const mid = Math.floor(n.length / 2);
      return n.length % 2 ? n[mid] : (n[mid - 1] + n[mid]) / 2;
    },
  ],
  [
    'ROUND(S1!A1/3,2)',
    (o) => o.binary(o.ref(o.state.A, 1), 3, (x, y) => Math.round((x / y) * 100) / 100),
  ],
  [
    'IF(S1!A1>2,"big","small")',
    (o) => {
      const a = o.ref(o.state.A, 1);
      return isError(a) ? a : greater(a, 2) ? 'big' : 'small';
    },
  ],
  [
    'COUNT(S1!A1:A5)+COUNTA(S1!A1:A5)',
    (o) => numbers(o.A).length + o.A.filter((a) => a !== null).length,
  ],
  ['SUBTOTAL(9,S1!A1:A5)', (o) => o.sum(o.A)],
  ['SUM(Inputs)', (o) => o.sum(o.A)],
  [
    'IFERROR(1/(S1!A1-1),0)',
    (o) => {
      const v = o.binary(o.ref(o.state.A, 1), 1, (x, y) => x - y);
      return isError(v) || v === 0 ? 0 : 1 / (v as number);
    },
  ],
  [
    'S1!A1&"-"&S1!B1',
    (o) => {
      const [a, b] = [o.ref(o.state.A, 1), o.ref(o.state.B, 1)];
      if (isError(a)) return a;
      if (isError(b)) return b;
      return `${a ?? ''}-${b ?? ''}`;
    },
  ],
  [
    'SUM(S1!B1:INDEX(S1!B1:B5,S1!A1))',
    (o) => {
      const a = arith(o.ref(o.state.A, 1));
      if (isError(a)) return a;
      return a < 1 || a > o.B.length ? REF : o.sum(o.B.slice(0, a));
    },
  ],
  // a range read further than written (excel-functions.ts: stretched)
  [
    'SUMIF(S1!A1:A5,">2",S1!B1)',
    (o) =>
      o.state.at(1)
        ? o.A.reduce<number>(
            (s, a, i) =>
              s +
              (typeof a === 'number' && a > 2 && typeof o.B[i] === 'number'
                ? (o.B[i] as number)
                : 0),
            0,
          )
        : REF,
  ],
  ['LOOKUP(99,S1!A1:A5,S1!B1)', (o) => (o.state.at(1) ? lastNumberBeside(o) : REF)],
  // the kind of a cell, or its formula's text
  [
    'ISFORMULA(S1!A4)',
    (o) => {
      const f = o.formulaAt(4);
      return isError(f) ? f : f !== null;
    },
  ],
  [
    'FORMULATEXT(S1!A4)',
    (o) => {
      const f = o.formulaAt(4);
      return isError(f) ? f : f === null ? { error: '#N/A' } : `=${f}`;
    },
  ],
  [
    'ISFORMULA(S1!A2)',
    (o) => {
      const f = o.formulaAt(2);
      return isError(f) ? f : f !== null;
    },
  ],
  // position and shape
  ['ROW()', (_o, row) => row],
  [
    'ROW(S1!A3)',
    (o) => {
      const now = o.state.at(3);
      return now || REF;
    },
  ],
  ['ROWS(S1!A1:A5)', (o) => o.state.hi - o.state.lo + 1],
  [
    'MATCH(4,S1!A1:A5,0)',
    (o) => {
      const i = o.A.indexOf(4);
      return i < 0 ? { error: '#N/A' } : i + 1;
    },
  ],
  ['INDEX(S1!B1:B5,3)', (o) => o.B[2] ?? null],
  ['COUNTBLANK(S1!A1:A5)', (o) => o.A.filter((a) => a === null || a === '').length],
  ['CELL("contents",S1!A2)', (o) => o.ref(o.state.A, 2) ?? ''],
  [
    'OFFSET(S1!A1,2,0)',
    (o) => {
      const top = o.state.at(1);
      return top ? (o.state.A.get(top + 2) ?? 0) : REF;
    },
  ],
  [
    'INDIRECT("S1!A"&S1!A1)',
    (o) => {
      const a = arith(o.ref(o.state.A, 1));
      if (isError(a)) return a;
      return a >= 1 ? (o.state.A.get(a) ?? 0) : REF;
    },
  ],
];

interface Operation {
  name: string;
  edit: CellEdit;
  state: (s: State) => State;
}

const setTo =
  (column: 'A' | 'B', row: number, value: Value, formula?: string) =>
  (s: State): State => {
    const map = new Map(s[column]);
    if (value === null) map.delete(row);
    else map.set(row, value);
    const F = new Map(s.F);
    if (column === 'A' && formula) F.set(row, formula);
    else if (column === 'A') F.delete(row);
    return { ...s, [column]: map, F };
  };

const shifted = <T>(map: Map<number, T>, move: (row: number) => number): Map<number, T> => {
  const out = new Map<number, T>();
  for (const [row, value] of map) {
    const to = move(row);
    if (to) out.set(to, value);
  }
  return out;
};

const inserted =
  (at: number) =>
  (s: State): State => ({
    A: shifted(s.A, (r) => (r >= at ? r + 1 : r)),
    B: shifted(s.B, (r) => (r >= at ? r + 1 : r)),
    F: shifted(s.F, (r) => (r >= at ? r + 1 : r)),
    lo: s.lo >= at ? s.lo + 1 : s.lo,
    hi: s.hi >= at ? s.hi + 1 : s.hi,
    at: (row) => {
      const now = s.at(row);
      return now && now >= at ? now + 1 : now;
    },
  });

const deleted =
  (at: number) =>
  (s: State): State => ({
    A: shifted(s.A, (r) => (r === at ? 0 : r > at ? r - 1 : r)),
    B: shifted(s.B, (r) => (r === at ? 0 : r > at ? r - 1 : r)),
    F: shifted(s.F, (r) => (r === at ? 0 : r > at ? r - 1 : r)),
    lo: s.lo > at ? s.lo - 1 : s.lo,
    hi: s.hi >= at ? s.hi - 1 : s.hi,
    at: (row) => {
      const now = s.at(row);
      return now === at ? 0 : now > at ? now - 1 : now;
    },
  });

const set = (addr: string, input: string): CellEdit => ({ kind: 'set', sheet: 'S1', addr, input });

const OPERATIONS: Operation[] = [
  { name: 'A2 typed 7', edit: set('A2', '7'), state: setTo('A', 2, 7) },
  { name: 'A1 typed 4', edit: set('A1', '4'), state: setTo('A', 1, 4) },
  { name: 'B4 typed 100', edit: set('B4', '100'), state: setTo('B', 4, 100) },
  { name: 'A3 typed as text', edit: set('A3', "'x"), state: setTo('A', 3, 'x') },
  { name: 'A2 cleared', edit: set('A2', ''), state: setTo('A', 2, null) },
  { name: 'A2 becomes a formula', edit: set('A2', '=1+1'), state: setTo('A', 2, 2, '1+1') },
  { name: 'A4 becomes a constant', edit: set('A4', '4'), state: setTo('A', 4, 4) },
  {
    name: 'a row inserted above',
    edit: { kind: 'insertRow', sheet: 'S1', row: 1 },
    state: inserted(1),
  },
  {
    name: 'a row inserted inside',
    edit: { kind: 'insertRow', sheet: 'S1', row: 3 },
    state: inserted(3),
  },
  {
    name: 'a row deleted inside',
    edit: { kind: 'deleteRow', sheet: 'S1', row: 4 },
    state: deleted(4),
  },
  {
    name: 'the first row deleted',
    edit: { kind: 'deleteRow', sheet: 'S1', row: 1 },
    state: deleted(1),
  },
  {
    name: 'a row deleted below',
    edit: { kind: 'deleteRow', sheet: 'S1', row: 8 },
    state: deleted(8),
  },
];

const escape = (text: string) =>
  text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('"', '&quot;');

/** A cell's XML with `value`: a number, text, a logical or an error; a formula's cached result. */
function cellXml(addr: string, value: Value, formula?: string): string {
  const f = formula ? `<f>${escape(formula)}</f>` : '';
  if (value === null) return formula ? `<c r="${addr}">${f}</c>` : '';
  if (typeof value === 'number') return `<c r="${addr}">${f}<v>${value}</v></c>`;
  if (typeof value === 'boolean') return `<c r="${addr}" t="b">${f}<v>${value ? 1 : 0}</v></c>`;
  if (isError(value)) return `<c r="${addr}" t="e">${f}<v>${value.error}</v></c>`;
  return formula
    ? `<c r="${addr}" t="str">${f}<v>${escape(value)}</v></c>`
    : `<c r="${addr}" t="inlineStr"><is><t>${escape(value)}</t></is></c>`;
}

/** The workbook of a state with no rows moved: S1's inputs, and F's formulas with Excel's values. */
function bookOf(state: State): Buffer {
  const oracle = oracleOf(state);
  const s1 = [1, 2, 3, 4, 5]
    .map(
      (r) =>
        `<row r="${r}">${cellXml(`A${r}`, state.A.get(r) ?? null, state.F.get(r))}${cellXml(`B${r}`, state.B.get(r) ?? null)}</row>`,
    )
    .join('');
  const f = TEMPLATES.map(
    ([formula, excel], i) =>
      `<row r="${i + 1}">${cellXml(`A${i + 1}`, excel(oracle, i + 1), formula)}</row>`,
  ).join('');
  return buildZip(
    workbookParts(
      [worksheet(`<sheetData>${s1}</sheetData>`), worksheet(`<sheetData>${f}</sheetData>`)],
      '<definedNames><definedName name="Inputs">S1!$A$1:$A$5</definedName></definedNames>',
    ),
  );
}

const same = (got: CellValue | undefined, want: Value): boolean => {
  if (typeof want === 'number')
    return typeof got === 'number' && Math.abs(got - want) <= 1e-9 * Math.max(1, Math.abs(want));
  if (isError(want))
    return typeof got === 'object' && got !== null && 'error' in got && got.error === want.error;
  if (want === null) return got === null || got === undefined || got === 0;
  return got === want;
};

/** Each template's outcome in a written file: right, marked, or what it wrongly holds. */
async function outcomes(
  out: { buffer: Buffer; notRecalculated?: string[] },
  state: State,
): Promise<string[]> {
  const model = await parseXlsx(out.buffer);
  const f = model.sheets.find((sheet) => sheet.name === 'S2');
  const marked = new Set((out.notRecalculated ?? []).map((name) => name.replaceAll("'", '')));
  const oracle = oracleOf(state);
  return TEMPLATES.map(([formula, excel], i) => {
    if (marked.has(`S2!A${i + 1}`)) return `${formula}: marked`;
    const got = f?.cells[`${i + 1}:1`]?.value;
    const want = excel(oracle, i + 1);
    return same(got, want)
      ? `${formula}: right`
      : `${formula}: WRONG ${JSON.stringify(got)}, Excel ${JSON.stringify(want)}`;
  });
}

/**
 * The marks a merged version inherits from its parents, as the app keeps them
 * (server/work/tasks/marks.ts): a parent's mark stays where the merged file
 * holds the same formula and stored value at that address. A side that made
 * the same edit as the other carries its marks this way, not in the merge's.
 */
async function inheritedMarks(
  merged: Buffer,
  parents: Array<{ buffer: Buffer; notRecalculated?: string[] }>,
): Promise<string[]> {
  const after = await parseXlsx(merged);
  const out: string[] = [];
  for (const parent of parents) {
    if (!parent.notRecalculated?.length) continue;
    const before = await parseXlsx(parent.buffer);
    for (const ref of parent.notRecalculated) {
      const [sheet, a1] = ref.replaceAll("'", '').split('!');
      const { r, c } = parseA1(a1);
      const was = before.sheets.find((one) => one.name === sheet)?.cells[`${r}:${c}`];
      const is = after.sheets.find((one) => one.name === sheet)?.cells[`${r}:${c}`];
      if (
        was &&
        is &&
        was.formula === is.formula &&
        JSON.stringify(was.value) === JSON.stringify(is.value)
      )
        out.push(ref);
    }
  }
  return out;
}

const wrong = (lines: string[]) => lines.filter((line) => line.includes('WRONG'));

describe('every template × every operation is right or marked', () => {
  const base = bookOf(START);

  it.each(OPERATIONS)('as an edit: $name', async (operation) => {
    const out = await applyEditsDetailed(base, [operation.edit]);
    expect(wrong(await outcomes(out, operation.state(START)))).toEqual([]);
  });

  // the other side changes B5 (an input S2 reads); the operation is made by the draft, by Main,
  // or by both: the merge asks nothing, and every value is right or marked
  const changedB5 = setTo('B', 5, 60)(START);
  const WHO = [
    ['the draft', false, true],
    ['Main', true, false],
    ['both', true, true],
  ] as const;
  describe.each(WHO)('through a merge, the operation by %s', (_who, byMain, byDraft) => {
    it.each(OPERATIONS)('$name', async (operation) => {
      const edited = async (file: Buffer, by: boolean) =>
        by ? await applyEditsDetailed(file, [operation.edit]) : { buffer: file };
      // B5 is changed on the side that does not make the operation (on Main when both do)
      const mainOut = await edited(byDraft ? bookOf(changedB5) : base, byMain);
      const draftOut = await edited(byDraft ? base : bookOf(changedB5), byDraft);
      const [main, draft] = [mainOut.buffer, draftOut.buffer];
      const [b, m, d] = await Promise.all(
        [base, main, draft].map((file) => xlsxEngine.parse(file)),
      );
      const result = xlsxEngine.merge(b, m, d, {});
      expect(result.conflicts).toEqual([]);
      const written = await result.write({ base, main, branch: draft });
      const marks = [
        ...(written.notRecalculated ?? []),
        ...(await inheritedMarks(written.buffer, [mainOut, draftOut])),
      ];
      expect(
        wrong(await outcomes({ ...written, notRecalculated: marks }, operation.state(changedB5))),
      ).toEqual([]);
    });
  });

  it('the oracle agrees with the values Excel would store at the start', async () => {
    const model = await parseXlsx(base);
    const f = model.sheets.find((sheet) => sheet.name === 'S2');
    const oracle = oracleOf(START);
    for (const [i, [, excel]] of TEMPLATES.entries())
      expect(same(f?.cells[`${i + 1}:1`]?.value, excel(oracle, i + 1))).toBe(true);
  });
});
