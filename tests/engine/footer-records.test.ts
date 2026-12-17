/**
 * A footer total over a block of records, each side changing the block by
 * records only: inserting at either edge or in the middle, deleting an edge
 * record, sorting, moving one record to the top or the end, editing an
 * amount. Each side's own total covers all of its records. Whatever the
 * two did, the merged total covers every record of the merged block and
 * nothing else, and the self-check passes (the seventeenth review, must 1:
 * a range moved by its two end rows left records out of it, silently).
 * Also: the self-check names a total that leaves a record out, by itself,
 * whatever the merge wrote.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

type Rec = readonly [name: string, amount: number];

const text = (at: string, v: string) => `<c r="${at}" t="inlineStr"><is><t>${v}</t></is></c>`;

/** Header, the records from row 2, a blank row, then the total over all of them. */
function book(recs: readonly Rec[], total = `SUM(B2:B${recs.length + 1})`): Buffer {
  const rows = [`<row r="1">${text('A1', 'Name')}${text('B1', 'Amount')}</row>`];
  recs.forEach(([name, amount], k) =>
    rows.push(
      `<row r="${k + 2}">${text(`A${k + 2}`, name)}<c r="B${k + 2}"><v>${amount}</v></c></row>`,
    ),
  );
  const r = recs.length + 3;
  const sum = recs.reduce((s, [, amount]) => s + amount, 0);
  rows.push(
    `<row r="${r}">${text(`A${r}`, 'Total')}<c r="B${r}"><f>${total}</f><v>${sum}</v></c></row>`,
  );
  return buildZip(workbookParts([worksheet(`<sheetData>${rows.join('')}</sheetData>`)]));
}

/** A small seeded generator, so a failure names its seed. */
function random(seed: number): (n: number) => number {
  let state = seed * 2_654_435_761;
  return (n) => {
    state = (state ^ (state << 13)) >>> 0;
    state = (state ^ (state >>> 17)) >>> 0;
    state = (state ^ (state << 5)) >>> 0;
    return state % n;
  };
}

const OPERATIONS = [
  'insert-first',
  'insert-after-first',
  'insert-before-last',
  'insert-last',
  'insert-middle',
  'delete-first',
  'delete-last',
  'sort-up',
  'sort-down',
  'move-to-top',
  'move-to-end',
  'edit',
] as const;
type Operation = (typeof OPERATIONS)[number];

function apply(
  recs: readonly Rec[],
  op: Operation,
  pick: (n: number) => number,
  tag: string,
): Rec[] {
  const out = [...recs];
  const added: Rec = [`New ${tag}`, 1000 + pick(9000)];
  const last = out.length - 1;
  switch (op) {
    case 'insert-first':
      return [added, ...out];
    case 'insert-after-first':
      return [out[0], added, ...out.slice(1)];
    case 'insert-before-last':
      return [...out.slice(0, last), added, out[last]];
    case 'insert-last':
      return [...out, added];
    case 'insert-middle': {
      const at = 1 + pick(Math.max(1, out.length - 1));
      return [...out.slice(0, at), added, ...out.slice(at)];
    }
    case 'delete-first':
      return out.slice(1);
    case 'delete-last':
      return out.slice(0, last);
    case 'sort-up':
      return out.toSorted((a, b) => a[1] - b[1]);
    case 'sort-down':
      return out.toSorted((a, b) => b[1] - a[1]);
    case 'move-to-top': {
      const at = 1 + pick(last);
      return [out[at], ...out.slice(0, at), ...out.slice(at + 1)];
    }
    case 'move-to-end': {
      const at = pick(last);
      return [...out.slice(0, at), ...out.slice(at + 1), out[at]];
    }
    case 'edit': {
      const at = pick(out.length);
      out[at] = [out[at][0], out[at][1] + 1 + pick(50)];
      return out;
    }
  }
}

const NAMES = ['Alice', 'Bob', 'Carol', 'Dave', 'Erin', 'Frank', 'Grace', 'Heidi', 'Ivan'];

/** A starting point, built and read once: the generated cases share five. */
const bases = new Map<string, Promise<{ file: Buffer; model: WorkbookModel }>>();
function baseOf(recs: readonly Rec[]) {
  const key = JSON.stringify(recs);
  let out = bases.get(key);
  if (!out) {
    const file = book(recs);
    out = xlsxEngine.parse(file).then((model) => ({ file, model }));
    bases.set(key, out);
  }
  return out;
}

async function merged(base: readonly Rec[], main: readonly Rec[], draft: readonly Rec[]) {
  const start = await baseOf(base);
  const files = [start.file, book(main), book(draft)];
  const [m, d] = await Promise.all(files.slice(1).map((file) => xlsxEngine.parse(file)));
  const b = start.model;
  const result = xlsxEngine.merge(b, m, d, {});
  if (result.unresolved.length) return { conflicts: result.conflicts.map((c) => c.id) };
  const written = await result.write({ base: files[0], main: files[1], branch: files[2] });
  const back = await xlsxEngine.parse(written.buffer);
  const sheet = back.sheets[0];
  const records: number[] = [];
  let total: { r: number; formula: string } | undefined;
  for (const cell of Object.values(sheet.cells)) {
    if (cell.c !== 1 || cell.r === 1) continue;
    if (cell.value === 'Total') {
      const sum = sheet.cells[`${cell.r}:2`];
      total = { r: cell.r, formula: sum?.formula ?? '' };
    } else if (typeof cell.value === 'string' && cell.value) records.push(cell.r);
  }
  return { records, total, check: result.selfCheck(back) };
}

describe('footer totals over records both sides changed', () => {
  // every ordered pair of changes, once each: 144 merges. It drew 250 pairs from a seed each, which
  // repeated pairs and reached only 115 of the 144, and each merge recalculates and writes its file,
  // so it ran past its time. The starting point cycles through 4 to 8 records, so each change on
  // either side meets every size; where a change picks a place or an amount, the seed picks it.
  it('cover every merged record, over every pair of changes', async () => {
    const failures: string[] = [];
    let merges = 0;
    for (const [m, mainOp] of OPERATIONS.entries())
      for (const [d, draftOp] of OPERATIONS.entries()) {
        const seed = m * OPERATIONS.length + d + 1;
        const pick = random(seed);
        const base: Rec[] = NAMES.slice(0, 4 + (seed % 5)).map((name, k) => [name, (k + 1) * 100]);
        const main = apply(base, mainOp, pick, 'M');
        const draft = apply(base, draftOp, pick, 'D');
        const out = await merged(base, main, draft);
        const label = `seed ${seed}: ${base.length} records, Main ${mainOp}, draft ${draftOp}`;
        if ('conflicts' in out) continue;
        merges++;
        const { records, total, check } = out;
        if (!check.ok) failures.push(`${label}: self-check ${JSON.stringify(check.residue)}`);
        const range = /^SUM\(B(\d+):B(\d+)\)$/.exec(total?.formula ?? '');
        const [first, last] = [Math.min(...records), Math.max(...records)];
        if (!range || Number(range[1]) !== first || Number(range[2]) !== last)
          failures.push(`${label}: records ${first}..${last}, total =${total?.formula}`);
      }
    expect(failures).toEqual([]);
    // 139 of the 144 merge without asking
    expect(merges).toBeGreaterThan(130);
  }, 60_000);

  it('names a total that leaves out a record, whatever the merge wrote', async () => {
    const base: Rec[] = [
      ['Alice', 100],
      ['Bob', 200],
      ['Carol', 300],
      ['Dave', 400],
    ];
    const main: Rec[] = [...base.slice(0, 3), ['Zed', 5000], base[3]];
    const draft = base.slice(0, 3);
    const files = [book(base), book(main), book(draft)];
    const [b, m, d] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(b, m, d, {});
    // the merged file as a merge moving the range by its end rows wrote it: Zed left out
    const wrong = await xlsxEngine.parse(book([...base.slice(0, 3), ['Zed', 5000]], 'SUM(B2:B4)'));
    const check = result.selfCheck(wrong);
    expect(check.ok).toBe(false);
    expect(check.residue.join('\n')).toMatch(/=SUM\(B2:B4\), leaves out a record/);
    // and the right one passes
    const right = await xlsxEngine.parse(book([...base.slice(0, 3), ['Zed', 5000]]));
    expect(result.selfCheck(right).residue).toEqual([]);
  });
});
