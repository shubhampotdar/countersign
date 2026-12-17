/**
 * Every kind of spreadsheet change, checked on a real-size workbook (12 sheets,
 * ~3,400 formula cells: scripts/lib/bayview.ts) using the same scenarios the
 * demo seed uses (scripts/lib/scenarios.ts).
 */
import { beforeAll, describe, expect, it } from 'vitest';
import { baseConfig, buildBayview, type BayviewConfig } from '../../scripts/lib/bayview';
import { baseFundConfig, buildFund } from '../../scripts/lib/fund';
import { buildPsa, buyerComments, psaV1, sellerMarkup } from '../../scripts/lib/psa';
import { bayview, fund } from '../../scripts/lib/scenarios';
import { engineFor } from '../../src/engine';
import { diffDocs } from '../../src/engine/docx/diff';
import { parseDocx } from '../../src/engine/docx/parse';
import { redlineDocx } from '../../src/engine/docx/redline';
import { diffWorkbooks, type SheetDiff, type WorkbookDiff } from '../../src/engine/xlsx/diff';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
import { must } from '../helpers';
import { cpuMsSince, cpuStart } from './builders/cpu-time';

const models = new Map<string, WorkbookModel>();
const buffers = new Map<string, Buffer>();
async function build(name: string, cfg: BayviewConfig): Promise<WorkbookModel> {
  let parsed = models.get(name);
  if (!parsed) {
    const buf = await buildBayview(cfg);
    buffers.set(name, buf);
    parsed = await parseXlsx(buf);
    models.set(name, parsed);
  }
  return parsed;
}
/** The bytes of a workbook built earlier by `build`. */
const built = (name: string): Buffer => must(buffers.get(name), `a built workbook "${name}"`);
const sheet = (d: WorkbookDiff, name: string): SheetDiff =>
  must(
    d.sheets.find((s) => s.newName === name || s.oldName === name),
    `a diff of sheet "${name}"`,
  );
const nonRecalc = (s: SheetDiff) => s.changes.filter((c) => c.type !== 'recalc');

/** The seeded Main versions: the starting workbook, then after each of three merged requests. */
let v1: BayviewConfig;
let m1: BayviewConfig;
let m2: BayviewConfig;
let m3: BayviewConfig;
beforeAll(async () => {
  v1 = baseConfig();
  m1 = bayview.estoppels(v1);
  m2 = bayview.tidy(m1);
  m3 = bayview.floating(m2);
  await Promise.all([build('v1', v1), build('m1', m1), build('m2', m2), build('m3', m3)]);
}, 60000);

describe('change kinds on a 3,400-formula workbook', () => {
  it('builds a workbook of real size (10+ sheets, 3,000+ formulas)', async () => {
    const m = await build('v1', v1);
    const formulas = m.sheets.reduce(
      (n, s) => n + Object.values(s.cells).filter((c) => c.formula).length,
      0,
    );
    expect(m.sheets.length).toBeGreaterThanOrEqual(10);
    expect(formulas).toBeGreaterThan(3000);
  });

  it('classifies a changed formula as a formula change, not an input', async () => {
    const d = diffWorkbooks(await build('m3', m3), await build('exit', bayview.exitFix(m3)));
    expect(d.counts.formula).toBe(1);
    expect(d.counts.input).toBe(0);
    const ch = nonRecalc(sheet(d, 'Returns'))[0];
    expect(ch.type).toBe('formula');
    expect(ch.newAddr).toBe('L9');
    expect(ch.after?.formula).toContain('(1+Assumptions!');
  });

  it('groups a formula changed across 120 months into one run, without deleting and inserting rows', async () => {
    const d = diffWorkbooks(
      await build('m3', m3),
      await build('growth', bayview.growthSchedule(m3)),
    );
    const mcf = sheet(d, 'Monthly CF');
    expect(mcf.structural).toEqual([]);
    const runs = mcf.runs.filter((r) => r.type === 'formula');
    expect(runs).toHaveLength(1);
    expect(runs[0]).toMatchObject({ range: 'B7:DQ7', count: 120, label: 'Gross potential rent' });
    // the two rows the request adds to the annual sheet are inserted rows; nothing else there changed formula
    const acf = sheet(d, 'Annual CF');
    expect(acf.structural.map((s) => [s.kind, s.label])).toEqual([
      ['row-inserted', 'Rent growth (broker schedule)'],
      ['row-inserted', 'Rent index'],
    ]);
    expect(acf.counts.formula).toBe(0);
  });

  it('flags formulas typed over with numbers and groups them into one run', async () => {
    const d = diffWorkbooks(await build('m3', m3), await build('hard', bayview.hardcodeOpex(m3)));
    expect(d.counts.hardcoded).toBe(12);
    expect(d.counts.formula).toBe(12);
    const runs = sheet(d, 'Monthly CF').runs.filter((r) => r.hardcoded);
    expect(runs).toHaveLength(1);
    expect(runs[0]).toMatchObject({ range: 'B12:M12', count: 12 });
    expect(d.summary).toContain('12 formulas (all replaced by typed numbers)');
  });

  it('reports formatting-only changes as formatting only', async () => {
    const d = diffWorkbooks(await build('m3', m3), await build('fmt', bayview.formatting(m3)));
    expect(d.counts).toMatchObject({
      input: 0,
      formula: 0,
      recalc: 0,
      rowsInserted: 0,
      colsInserted: 0,
    });
    expect(d.counts.format).toBe(24);
  });

  it('reports rows inserted inside a summed range and rows deleted, not the references they shifted', async () => {
    const d = diffWorkbooks(await build('v1', v1), await build('m1', m1));
    const rr = sheet(d, 'Rent Roll');
    expect(rr.structural.filter((s) => s.kind === 'row-inserted').map((s) => s.label)).toEqual([
      'Bayview Vascular Institute',
      'Sutter Creek Dialysis',
      'Marina Spine Center',
    ]);
    expect(rr.structural.filter((s) => s.kind === 'row-deleted').map((s) => s.label)).toEqual([
      'Sea Cliff Audiology',
      'Pine Street Lab Services',
    ]);
    // SUM(J5:J52) became SUM(J5:J53): an expanded range, which is what Excel does, so not a change
    expect(d.counts.formula).toBe(0);
    expect(d.counts.input).toBe(4);
  });

  it('reports only the two real formula edits when three rows are inserted above most references', async () => {
    const d = diffWorkbooks(await build('m2', m2), await build('m3', m3));
    expect(
      sheet(d, 'Assumptions').structural.filter((s) => s.kind === 'row-inserted'),
    ).toHaveLength(3);
    // the loan sizing formula, and the interest formula on 120 rows of the debt schedule (one run)
    expect(d.counts.formula).toBe(121);
    const debtRuns = sheet(d, 'Debt').runs.filter((r) => r.type === 'formula');
    expect(debtRuns).toHaveLength(1);
    expect(debtRuns[0]).toMatchObject({ range: 'D6:D125', count: 120, label: 'Interest' });
    expect(sheet(d, 'Debt').structural).toEqual([]);
  });

  it('aligns an inserted and a deleted column exactly, without reporting shifted formulas', async () => {
    const d = diffWorkbooks(await build('m3', m3), await build('cols', bayview.creditColumn(m3)));
    const rr = sheet(d, 'Rent Roll');
    expect(rr.structural.map((s) => [s.kind, s.index, s.label])).toEqual([
      ['col-inserted', 2, 'Credit rating'],
      ['col-deleted', 4, 'Recovery type'],
    ]);
    expect(d.counts).toMatchObject({
      input: 0,
      formula: 0,
      recalc: 0,
      colsInserted: 1,
      colsDeleted: 1,
    });
  });

  it('reports a renamed sheet as a rename, not a removal and an addition, nor the formulas pointing at it', async () => {
    const d = diffWorkbooks(await build('m1', m1), await build('m2', m2));
    expect(d.counts).toMatchObject({
      sheetsRenamed: 1,
      sheetsRemoved: 1,
      sheetsAdded: 0,
      formula: 0,
    });
    expect(d.sheets.find((s) => s.status === 'renamed')).toMatchObject({
      oldName: 'Capex',
      newName: 'Capital Plan',
    });
    expect(d.sheets.find((s) => s.status === 'removed')?.oldName).toBe('Sale Comps');
    expect(sheet(d, 'Monthly CF').status).toBe('unchanged');
  });

  it('reports a new sheet and a summary row that reads from it, with no formula changes', async () => {
    const d = diffWorkbooks(await build('m3', m3), await build('exp', bayview.expirations(m3)));
    expect(d.sheets.find((s) => s.status === 'added')?.newName).toBe('Lease Expirations');
    expect(sheet(d, 'Summary').structural.map((s) => s.label)).toEqual([
      'Rent rolling in 2027–2029',
    ]);
    expect(d.counts.formula).toBe(0);
  });

  it('counts every kind of change in the "everything" request, each count matching the changes listed', async () => {
    const d = diffWorkbooks(await build('m3', m3), await build('all', bayview.everything(m3)));
    for (const k of [
      'input',
      'formula',
      'hardcoded',
      'recalc',
      'format',
      'rowsInserted',
      'rowsDeleted',
      'colsInserted',
      'colsDeleted',
      'sheetsAdded',
      'sheetsRemoved',
      'sheetsRenamed',
    ] as const) {
      expect(d.counts[k], k).toBeGreaterThan(0);
    }
    for (const s of d.sheets) {
      // runs cover every changed cell exactly once
      expect(s.runs.reduce((n, r) => n + r.count, 0)).toBe(s.changes.length);
      for (const t of ['input', 'formula', 'recalc', 'format'] as const)
        expect(s.counts[t]).toBe(s.changes.filter((c) => c.type === t).length);
      expect(
        s.counts.rowsInserted + s.counts.rowsDeleted + s.counts.colsInserted + s.counts.colsDeleted,
      ).toBe(s.structural.length);
    }
    const total = d.sheets.reduce((n, s) => n + s.changes.length, 0);
    expect(total).toBe(d.counts.input + d.counts.formula + d.counts.recalc + d.counts.format);
  });

  it('diffs a real-size workbook quickly', async () => {
    const [a, b] = [await build('m3', m3), await build('all', bayview.everything(m3))];
    const t0 = cpuStart();
    diffWorkbooks(a, b);
    // about 150 ms under plain node; vitest instrumentation makes it several times slower
    expect(cpuMsSince(t0)).toBeLessThan(3000);
  });
});

describe('merging structural and formatting change requests at size', () => {
  it('keeps a formatting change merged after Main moved, with the patch writer, and verifies it', async () => {
    const base = await build('m3', m3);
    const main = await build('exit', bayview.exitFix(m3));
    const draft = await build('fmt', bayview.formatting(m3));
    const res = engineFor('xlsx').merge(base, main, draft, {});
    expect(res.conflicts).toEqual([]);
    const out = await res.write({
      base: built('m3'),
      main: built('exit'),
      branch: built('fmt'),
    });
    expect(out.writer).toBe('patch');
    expect(out.notices).toEqual([]);
    const check = res.selfCheck(await parseXlsx(out.buffer));
    expect(check.ok).toBe(true);
    expect(check.confirmed.fromDraft).toBe(24);
  });

  it('reports conflicts between the seeded lender request and Main on a deleted row, a formula and an input', async () => {
    const res = engineFor('xlsx').merge(
      await build('v1', v1),
      await build('m3', m3),
      await build('lender', bayview.lenderTermSheet(v1)),
      {},
    );
    expect(
      res.conflicts.map((c) => [
        c.kind,
        c.sheet,
        c.location.split(' ')[0] === 'Row' ? 'row' : c.location,
      ]),
    ).toEqual([
      ['row-delete-edit', 'Rent Roll', 'row'],
      ['cell', 'Assumptions', 'B12'],
      ['cell', 'Assumptions', 'B13'],
    ]);
    const formula = res.conflicts[1];
    expect(formula.main?.formula).toContain('PMT');
    expect(formula.branch?.formula).toContain("'Annual CF'!B14/B18");
  });

  it('patches a column change behind Main (columns on the patch writer since round 11)', async () => {
    const res = engineFor('xlsx').merge(
      await build('m3', m3),
      await build('exit', bayview.exitFix(m3)),
      await build('cols', bayview.creditColumn(m3)),
      {},
    );
    const out = await res.write({
      base: built('m3'),
      main: built('exit'),
      branch: built('cols'),
    });
    expect(out.writer).toBe('patch');
    expect(out.notices.join('\n')).not.toMatch(/rebuilt/);
    expect(res.selfCheck(await parseXlsx(out.buffer)).ok).toBe(true);
  });
});

describe('a budget workbook of another shape', () => {
  it('reports a property row inserted inside the summed range, a new sheet, and a column swapped for another', async () => {
    const f2 = fund.september(baseFundConfig());
    const [a, b, c] = await Promise.all([
      buildFund(f2),
      buildFund(fund.lakeside(f2)),
      buildFund(fund.boardLayout(f2)),
    ]);
    const [ma, mb, mc] = await Promise.all([parseXlsx(a), parseXlsx(b), parseXlsx(c)]);
    const d1 = diffWorkbooks(ma, mb);
    expect(d1.counts).toMatchObject({ rowsInserted: 1, sheetsAdded: 1, formula: 0, input: 0 });
    const d2 = diffWorkbooks(ma, mc);
    expect(sheet(d2, 'By Property').structural.map((s) => [s.kind, s.label])).toEqual([
      ['col-deleted', 'Prior-year NOI'],
      ['col-inserted', 'Q4 forecast'],
    ]);
    expect(d2.counts.formula).toBe(0);
  });

  it('groups a forecast formula changed on every property into one vertical run', async () => {
    const f2 = fund.september(baseFundConfig());
    const [ma, mb] = await Promise.all([
      buildFund(f2).then(parseXlsx),
      buildFund(fund.octoberReforecast(f2)).then(parseXlsx),
    ]);
    const runs = sheet(diffWorkbooks(ma, mb), 'By Property').runs.filter(
      (r) => r.type === 'formula',
    );
    expect(runs).toHaveLength(1);
    expect(runs[0]).toMatchObject({ range: 'I5:I12', count: 8, label: 'FY forecast' });
  });
});

describe('a 76-paragraph purchase agreement', () => {
  it('finds inserted, deleted and moved paragraphs as well as word-level edits', async () => {
    const p2 = buyerComments(psaV1());
    const p3 = sellerMarkup(p2);
    const [a, b] = await Promise.all([buildPsa(p2).then(parseDocx), buildPsa(p3).then(parseDocx)]);
    expect(a.blocks.length).toBeGreaterThanOrEqual(60);
    const d = diffDocs(a, b);
    expect(d.counts).toMatchObject({ modified: 3, inserted: 2, deleted: 1, moved: 1 });
    const to = must(
      d.blocks.find((x) => x.move?.from !== undefined),
      'the moved paragraph',
    );
    const move = must(to.move, 'move details');
    const from = d.blocks[must(move.from, 'where the paragraph moved from')];
    expect(from.status).toBe('deleted');
    expect(from.section).toBe('5. Seller’s Representations');
    expect(to.section).toBe('13. Indemnification');
    expect(move.edited).toBe(true);
    expect(to.segments.some((s) => s.op === 'del' && s.text.includes('twelve'))).toBe(true);
    expect(d.summary).toContain('1 moved');
  });

  it('reports a paragraph moved without edits as a move, and its redline still round-trips', async () => {
    const p1 = psaV1();
    const p2 = p1.map((p) => [...p] as typeof p);
    const i = p2.findIndex((p) => p[1].startsWith('Seller shall not market the Property'));
    const [clause] = p2.splice(i, 1);
    p2.splice(
      p2.findIndex((p) => p[1].startsWith('Until Closing, Seller shall operate')),
      0,
      clause,
    );
    const [ba, bb] = await Promise.all([buildPsa(p1), buildPsa(p2)]);
    const d = diffDocs(await parseDocx(ba), await parseDocx(bb));
    expect(d.counts).toMatchObject({ moved: 1, inserted: 0, deleted: 0, modified: 0 });
    const moved = must(
      d.blocks.find((x) => x.move?.from !== undefined)?.move,
      'the moved paragraph',
    );
    expect(moved.edited).toBe(false);
    const red = await redlineDocx(ba, bb, 'David Okafor', new Date('2026-11-26T10:00:00Z'));
    expect((await parseDocx(red)).blocks.map((x) => x.text)).toEqual(
      (await parseDocx(bb)).blocks.map((x) => x.text),
    );
  });
});
