/**
 * Records moved are records (the sixteenth review, must 1). A sort or a row
 * moved reads as rows deleted and added elsewhere; the merge kept the moved
 * copy whatever the other side did, so a record deleted on one side came
 * back, a record both moved appeared twice, and two sorts gave more rows than
 * records, all silently. Each record now appears once unless deleted, and a
 * deletion sticks: deleted on one side and moved on the other is deleted (or
 * asked, where the mover edited it); moved by both into one order is one
 * copy; moved by both into different orders asks whose order (moves.ts).
 */
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import type { Resolutions } from '../../src/engine/types';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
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

const B: Rec[] = [
  ['Alice', 'North', 100],
  ['Bob', 'South', 200],
  ['Carol', 'East', 300],
  ['Dave', 'West', 400],
  ['Erin', 'North', 500],
  ['Frank', 'South', 600],
  ['Gina', 'East', 700],
  ['Hal', 'West', 800],
];
const byName = (recs: Rec[], descending = false) =>
  recs.toSorted((x, y) => (descending ? -1 : 1) * x[0].localeCompare(y[0]));
const byRegion = (recs: Rec[]) =>
  recs.toSorted((x, y) => x[1].localeCompare(y[1]) || x[0].localeCompare(y[0]));
const edited = (recs: Rec[], name: string, amount: number) =>
  recs.map((rec): Rec => (rec[0] === name ? [rec[0], rec[1], amount] : rec));
const without = (recs: Rec[], name: string) => recs.filter((rec) => rec[0] !== name);

/** The three versions as files, and as the engine reads them. */
async function versions(base: Rec[], main: Rec[], draft: Rec[]) {
  const files = [book(base), book(main), book(draft)];
  const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
  return { files, models: [b, m, d] };
}

/** The merge with these decisions, written and read back: its records, its conflicts and its own check. */
async function merged(base: Rec[], main: Rec[], draft: Rec[], resolutions: Resolutions = {}) {
  return mergedFrom(await versions(base, main, draft), resolutions);
}

async function mergedFrom(
  { files, models: [b, m, d] }: Awaited<ReturnType<typeof versions>>,
  resolutions: Resolutions,
) {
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
  return {
    records,
    conflicts: result.conflicts,
    unresolved: result.unresolved,
    check: result.selfCheck(back),
  };
}

describe('records moved on one side, deleted or moved on the other (the sixteenth review, must 1)', () => {
  it('e: the draft sorts, Main deletes Carol: Carol stays deleted', async () => {
    const out = await merged(B, without(B, 'Carol'), byName(B, true));
    expect(out.conflicts).toEqual([]);
    expect(out.records).toEqual(without(byName(B, true), 'Carol'));
    expect(out.check.ok).toBe(true);
  });

  it('Main sorts, the draft deletes Carol: Carol stays deleted', async () => {
    const out = await merged(B, byName(B, true), without(B, 'Carol'));
    expect(out.conflicts).toEqual([]);
    expect(out.records).toEqual(without(byName(B, true), 'Carol'));
    expect(out.check.ok).toBe(true);
  });

  it('the draft sorts and edits Carol, Main deletes her: asked; each option writes what it says', async () => {
    const draft = byName(edited(B, 'Carol', 333), true);
    const asked = await merged(B, without(B, 'Carol'), draft);
    expect(asked.conflicts.map((c) => c.description)).toEqual([
      'Main deleted this row (“Carol”), but this draft moved it to row 7 and edited it.',
    ]);
    const id = asked.conflicts[0].id;
    const deleted = await merged(B, without(B, 'Carol'), draft, { [id]: 'delete' });
    expect(deleted.records).toEqual(without(draft, 'Carol'));
    expect(deleted.check.ok).toBe(true);
    const kept = await merged(B, without(B, 'Carol'), draft, { [id]: 'keep' });
    expect(kept.records).toEqual(draft);
    expect(kept.check.ok).toBe(true);
  });

  it('g: two different sorts: asked whose order; each gives every record once, in that order', async () => {
    const [main, draft] = [byName(B, true), byRegion(B)];
    const asked = await merged(B, main, draft);
    expect(asked.conflicts).toHaveLength(1);
    const [conflict] = asked.conflicts;
    expect(conflict.options.map((option) => option.key)).toEqual(['main', 'branch']);
    for (const [key, order] of [
      ['main', main],
      ['branch', draft],
    ] as const) {
      const out = await merged(B, main, draft, { [conflict.id]: key });
      expect(out.records).toEqual(order);
      expect(out.check.ok).toBe(true);
    }
  });

  it('two different sorts, and both add the same record: asked whose order; that record once, either way', async () => {
    // the round-18 census, imball0202: both versions added "Williams" and sorted differently,
    // and the merge kept both copies
    const zed: Rec = ['Zed', 'North', 900];
    const [main, draft] = [byName([...B, zed], true), byRegion([...B, zed])];
    const asked = await merged(B, main, draft);
    const order = asked.conflicts.find((conflict) => conflict.options.length === 2);
    expect(order?.options.map((option) => option.key)).toEqual(['main', 'branch']);
    for (const [key, expected] of [
      ['main', main],
      ['branch', draft],
    ] as const) {
      const out = await merged(B, main, draft, { [order?.id ?? '']: key });
      expect(out.records.filter(([name]) => name === 'Zed')).toHaveLength(1);
      expect(out.records).toEqual(expected);
      expect(out.check.ok).toBe(true);
    }
  });

  it('l: both move Carol, to different places: asked; never two Carols', async () => {
    const main = [B[2], ...without(B, 'Carol')];
    const draft = [...without(B, 'Carol'), B[2]];
    const asked = await merged(B, main, draft);
    expect(asked.conflicts).toHaveLength(1);
    expect(asked.conflicts[0].main?.text).toBe(
      'Rows 2–9: Carol, Alice, Bob, Dave, Erin, Frank, Gina, Hal',
    );
    for (const [key, order] of [
      ['main', main],
      ['branch', draft],
    ] as const) {
      const out = await merged(B, main, draft, { [asked.conflicts[0].id]: key });
      expect(out.records).toEqual(order);
      expect(out.check.ok).toBe(true);
    }
  });

  it('h (should 5): both sort the same way, the draft edits Carol: one Carol, with the edit, and the check holds', async () => {
    const out = await merged(B, byName(B, true), byName(edited(B, 'Carol', 333), true));
    expect(out.conflicts).toEqual([]);
    expect(out.records).toEqual(byName(edited(B, 'Carol', 333), true));
    expect(out.check.ok).toBe(true);
  });

  it('the draft sorts and edits Bob’s amount, Main edits his region: one Bob with both', async () => {
    const main = B.map((rec): Rec => (rec[0] === 'Bob' ? ['Bob', 'North', 200] : rec));
    const draft = byName(edited(B, 'Bob', 250), true);
    const out = await merged(B, main, draft);
    expect(out.conflicts).toEqual([]);
    expect(out.records).toEqual(
      draft.map((rec): Rec => (rec[0] === 'Bob' ? ['Bob', 'North', 250] : rec)),
    );
    expect(out.check.ok).toBe(true);
  });
});

describe('an edit carried into a moved row (the sixteenth review, minor 1)', () => {
  it('Main edits Carol’s amount, the draft reverses the rows: her tax is recalculated, with no notice', async () => {
    const recs = B.slice(0, 4);
    const files = [book(recs), book(edited(recs, 'Carol', 333)), book(recs.toReversed())];
    const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(b, m, d, {});
    const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
    const sheet = (await xlsxEngine.parse(written.buffer)).sheets[0];
    expect(sheet.cells['3:1'].value).toBe('Carol');
    expect(sheet.cells['3:3'].value).toBe(333);
    expect(sheet.cells['3:4'].value).toBeCloseTo(66.6);
    expect(written.notices.filter((notice) => notice.includes('out of date'))).toEqual([]);
  });
});

// --- generated ---------------------------------------------------------------

type Op =
  | { kind: 'sort'; by: 'name' | 'amount' | 'region'; descending: boolean }
  | { kind: 'move'; from: number; to: number }
  | { kind: 'delete'; at: number }
  | { kind: 'edit'; at: number; amount: number };

const op: fc.Arbitrary<Op> = fc.oneof(
  fc.record({
    kind: fc.constant('sort' as const),
    by: fc.constantFrom('name' as const, 'amount' as const, 'region' as const),
    descending: fc.boolean(),
  }),
  fc.record({ kind: fc.constant('move' as const), from: fc.nat(20), to: fc.nat(20) }),
  fc.record({ kind: fc.constant('delete' as const), at: fc.nat(20) }),
  fc.record({
    kind: fc.constant('edit' as const),
    at: fc.nat(20),
    amount: fc.integer({ min: 1, max: 99 }),
  }),
);

const amountOf = (recs: Rec[], name: string) => recs.find((rec) => rec[0] === name)?.[2];

function applied(start: Rec[], ops: Op[]): Rec[] {
  let out = [...start];
  for (const one of ops) {
    if (one.kind === 'sort') {
      const key = { name: 0, region: 1, amount: 2 }[one.by];
      out = out.toSorted(
        (x, y) => String(x[key]).localeCompare(String(y[key])) || x[0].localeCompare(y[0]),
      );
      if (one.descending) out.reverse();
    } else if (one.kind === 'move' && out.length) {
      const [rec] = out.splice(one.from % out.length, 1);
      out.splice(one.to % (out.length + 1), 0, rec);
    } else if (one.kind === 'delete' && out.length > 2) out.splice(one.at % out.length, 1);
    // an amount no record holds (the others are hundreds), so an edited record is still itself
    else if (one.kind === 'edit' && out.length) {
      const at = one.at % out.length;
      out[at] = [out[at][0], out[at][1], out[at][2] + one.amount];
    }
  }
  return out;
}

describe('generated: sorts, moves, deletions and edits on both sides', () => {
  it('every record appears once unless deleted, a deletion sticks, and the check holds unasked, whatever is decided', async () => {
    await fc.assert(
      fc.asyncProperty(
        fc.integer({ min: 4, max: 8 }),
        fc.array(op, { minLength: 1, maxLength: 4 }),
        fc.array(op, { minLength: 1, maxLength: 4 }),
        fc.boolean(),
        async (count, mainOps, draftOps, lastOption) => {
          const base = B.slice(0, count);
          const [main, draft] = [applied(base, mainOps), applied(base, draftOps)];
          // every conflict decided, each by its first option or each by its last. A round reads only
          // the conflicts a merge leaves undecided, so the rounds read the files once and neither
          // recalculate nor write; the merge so decided is then made, written and read back
          const read = await versions(base, main, draft);
          const [b, m, d] = read.models;
          let resolutions: Resolutions = {};
          let round = mergeWorkbooks(b, m, d, resolutions, { recalc: false });
          for (let k = 0; k < 3 && round.unresolved.length; k++) {
            resolutions = { ...resolutions };
            for (const conflict of round.conflicts)
              resolutions[conflict.id] ??=
                (lastOption ? conflict.options.at(-1) : conflict.options[0])?.key ?? '';
            round = mergeWorkbooks(b, m, d, resolutions, { recalc: false });
          }
          const out = await mergedFrom(read, resolutions);
          const names = out.records.map(([name]) => name);
          const asked = out.conflicts.length > 0;
          // never a record twice
          expect(new Set(names).size).toBe(names.length);
          for (const [name, , amount] of base) {
            const [inMain, inDraft] = [amountOf(main, name), amountOf(draft, name)];
            if (inMain !== undefined && inDraft !== undefined) expect(names).toContain(name);
            // deleted on one side and not edited on the other: deleted, unless an option
            // the merge asked about kept it ("Keep Main’s rows" keeps the rows Main has)
            if (asked) continue;
            if (inMain === undefined && (inDraft === undefined || inDraft === amount))
              expect(names).not.toContain(name);
            if (inDraft === undefined && (inMain === undefined || inMain === amount))
              expect(names).not.toContain(name);
          }
          // unasked, the merge's own check holds. Asked, it may refuse (a safe outcome): a block of rows
          // taken from one side, over a record the other moved and edited, keeps the record with the
          // edit, which the check cannot yet explain (limitations.md)
          if (!asked) expect(out.check.ok, out.check.residue.join('\n')).toBe(true);
        },
      ),
      { numRuns: 60 },
    );
  });
});
