/**
 * Where a move came from: key outputs traced back to the edits upstream of
 * them, on the seeded 3,400-formula workbook (scripts/lib/scenarios.ts).
 */
import { beforeAll, describe, expect, it } from 'vitest';
import { baseConfig, buildBayview, type BayviewConfig } from '../../scripts/lib/bayview';
import { bayview as scenarios } from '../../scripts/lib/scenarios';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { outputImpact } from '../../src/engine/xlsx/outputs';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import {
  driversOf,
  editsOf,
  outputsFed,
  traceOutputs,
  upstream,
  type DriverRef,
} from '../../src/engine/xlsx/trace';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
import { must } from '../helpers';
import { cpuMsSince, cpuStart } from './builders/cpu-time';

const OUTPUTS = [
  ['Levered IRR', 20],
  ['Unlevered IRR', 21],
  ['Equity multiple', 22],
  ['Year-1 NOI', 11],
  ['Going-in cap rate', 12],
  ['Minimum DSCR', 17],
] as const;
const anchors = OUTPUTS.map(([label, r], i) => ({ id: i + 1, label, sheet: 'Summary', r, c: 2 }));
const id = (label: string): number =>
  must(
    anchors.find((a) => a.label === label),
    `an anchor for ${label}`,
  ).id;

/** The workbook after the estoppels, tidy-up and floating-rate change requests; every test starts from it. */
let m3: BayviewConfig;
let base: WorkbookModel;
const cache = new Map<string, WorkbookModel>();
async function model(name: string, cfg: BayviewConfig): Promise<WorkbookModel> {
  let parsed = cache.get(name);
  if (!parsed) {
    parsed = await parseXlsx(await buildBayview(cfg));
    cache.set(name, parsed);
  }
  return parsed;
}

/** The drivers traced for an output, failing the test when the output was not traced at all. */
function driversFor(trace: Map<number, DriverRef[]>, label: string): DriverRef[] {
  return must(trace.get(id(label)), `drivers of ${label}`);
}

async function traced(name: string, cfg: BayviewConfig) {
  const after = await model(name, cfg);
  const rows = outputImpact(base, anchors, base, after);
  const pos = (x: (typeof rows)[number]['before']) =>
    x ? { sheet: x.sheet, r: x.r, c: x.c } : null;
  const t = traceOutputs(
    base,
    after,
    diffWorkbooks(base, after),
    rows.map((r) => ({ id: r.id, before: pos(r.before), after: pos(r.after) })),
  );
  return { rows, t, after };
}
const labels = (ds: { label?: string; kind: string }[]) => ds.map((d) => d.label);

beforeAll(async () => {
  const v1 = baseConfig();
  m3 = scenarios.floating(scenarios.tidy(scenarios.estoppels(v1)));
  base = await model('m3', m3);
}, 60000);

describe('tracing key outputs to the edits that drive them', () => {
  it('lists a formula edit as the only driver of the outputs downstream of it', async () => {
    const { rows, t } = await traced('exit', scenarios.exitFix(m3));
    expect(driversFor(t, 'Levered IRR').map((d) => [d.kind, d.sheet, d.range])).toEqual([
      ['formula', 'Returns', 'L9'],
    ]);
    expect(
      must(
        rows.find((r) => r.label === 'Year-1 NOI'),
        'the Year-1 NOI row',
      ).changed,
    ).toBe(false);
    expect(t.get(id('Year-1 NOI'))).toEqual([]);
  });

  it('lists a formula changed across 120 months as one driver, alongside the rows it reads', async () => {
    const { t } = await traced('growth', scenarios.growthSchedule(m3));
    const ds = driversFor(t, 'Levered IRR');
    expect(ds.map((d) => [d.kind, d.range, d.count])).toEqual([
      ['formula', 'B7:DQ7', 120],
      ['rowsInserted', 'Row 5', 1],
      ['rowsInserted', 'Row 6', 1],
    ]);
    expect(ds[0].focus).toEqual({ sheet: 'Monthly CF', r: 7, c: 2, side: 'new' });
  });

  it('lists only the edits that feed an output (debt does not feed unlevered returns; exit cap does not feed NOI)', async () => {
    const { t } = await traced('all', scenarios.everything(m3));
    expect(labels(driversFor(t, 'Levered IRR'))).toContain('Interest · Year 1');
    expect(labels(driversFor(t, 'Unlevered IRR'))).not.toContain('Interest · Year 1');
    expect(labels(driversFor(t, 'Year-1 NOI'))).not.toContain('Exit cap rate');
    expect(labels(driversFor(t, 'Levered IRR'))).toContain('Exit cap rate');
    // the output cell's own formula edit is its first driver
    expect(driversFor(t, 'Going-in cap rate')[0]).toMatchObject({
      kind: 'formula',
      sheet: 'Summary',
      range: 'B12',
    });
    // nothing that only changes formatting, and nothing recalculated, is ever a driver
    for (const ds of t.values())
      for (const d of ds)
        expect([
          'formula',
          'hardcoded',
          'input',
          'rowsInserted',
          'rowsDeleted',
          'colsInserted',
          'colsDeleted',
          'sheetsAdded',
          'sheetsRemoved',
        ]).toContain(d.kind);
  });

  it('traces a deleted row in the old workbook and points to where it was', async () => {
    const { t } = await traced('all', scenarios.everything(m3));
    const del = driversFor(t, 'Year-1 NOI').find((d) => d.kind === 'rowsDeleted');
    expect(del).toMatchObject({
      label: 'Lombard Behavioral Health',
      sheet: 'Rent Roll',
      range: 'Row 22',
    });
    expect(must(del, 'a deleted-row driver').focus).toMatchObject({
      sheet: 'Rent Roll',
      r: 22,
      side: 'old',
    });
  });

  it('names the edits that moved a recalculated cell', async () => {
    const after = await model('growth', scenarios.growthSchedule(m3));
    const edits = editsOf(base, after, diffWorkbooks(base, after));
    // vacancy in month 14 only recalculated; it reads gross potential rent
    const ds = driversOf(base, after, edits, {
      after: { sheet: 'Monthly CF', r: 8, c: 15 },
      before: { sheet: 'Monthly CF', r: 8, c: 15 },
    });
    expect(ds.map((d) => d.range)).toEqual(['B7:DQ7', 'Row 5', 'Row 6']);
    // an assumption cell nothing changed upstream of
    expect(driversOf(base, after, edits, { after: { sheet: 'Assumptions', r: 5, c: 2 } })).toEqual(
      [],
    );
  });

  it('names the key outputs an edited cell feeds', async () => {
    const after = await model('all', scenarios.everything(m3));
    const outs = anchors.map((a) => ({
      id: a.id,
      label: a.label,
      before: { sheet: 'Summary', r: a.r, c: 2 },
      after: { sheet: 'Summary', r: a.r, c: 2 },
    }));
    // exit cap rate (Assumptions!B32)
    expect(
      outputsFed(base, after, { after: [{ sheet: 'Assumptions', r: 32, c: 2 }] }, outs),
    ).toEqual(['Levered IRR', 'Unlevered IRR', 'Equity multiple']);
    // the parking column on Properties feeds nothing
    expect(outputsFed(base, after, { after: [{ sheet: 'Properties', r: 5, c: 5 }] }, outs)).toEqual(
      [],
    );
  });

  it('caches upstream sets per workbook and computes them quickly on the big model', async () => {
    const after = await model('all', scenarios.everything(m3));
    const t0 = cpuStart();
    const up = upstream(after, { sheet: 'Returns', r: 16, c: 2 });
    const first = cpuMsSince(t0);
    expect(up.size).toBeGreaterThan(3000);
    expect(upstream(after, { sheet: 'Returns', r: 16, c: 2 })).toBe(up);
    expect(first).toBeLessThan(2000);
  });
});
