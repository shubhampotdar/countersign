/**
 * Prints which edits drive each Bayview key output in the seeded open change
 * requests, as the outputs panel shows them, with diff and trace timings.
 *
 *   npx tsx scripts/dev/trace-outputs.ts
 */
import {
  diffWorkbooks,
  outputImpact,
  parseXlsx,
  traceOutputs,
  type OutputAnchor,
} from '../../src/engine';
import { baseConfig, buildBayview, type BayviewConfig } from '../lib/bayview';
import { bayview } from '../lib/scenarios';

/** The key outputs on the Bayview summary, as the seed defines them. */
const KEY_OUTPUTS: Array<[string, number]> = [
  ['Levered IRR', 20],
  ['Unlevered IRR', 21],
  ['Equity multiple', 22],
  ['Year-1 NOI', 11],
  ['Going-in cap rate', 12],
  ['Minimum DSCR', 17],
];
const anchors: OutputAnchor[] = KEY_OUTPUTS.map(([label, r], i) => ({
  id: i + 1,
  label,
  sheet: 'Summary',
  r,
  c: 2,
}));

const elapsed = (from: number, to: number): string => `${(to - from).toFixed(0)} ms`;

const m3 = bayview.floating(bayview.tidy(bayview.estoppels(baseConfig())));
const main = await parseXlsx(await buildBayview(m3));
const requests: Array<[string, BayviewConfig]> = [
  ['growth', bayview.growthSchedule(m3)],
  ['exit', bayview.exitFix(m3)],
  ['hard', bayview.hardcodeOpex(m3)],
  ['fmt', bayview.formatting(m3)],
  ['cols', bayview.creditColumn(m3)],
  ['everything', bayview.everything(m3)],
];
for (const [name, config] of requests) {
  const draft = await parseXlsx(await buildBayview(config));
  const started = performance.now();
  const diff = diffWorkbooks(main, draft);
  const diffed = performance.now();
  const rows = outputImpact(main, anchors, main, draft);
  const drivers = traceOutputs(
    main,
    draft,
    diff,
    rows.map((row) => ({
      id: row.id,
      before: row.before && { sheet: row.before.sheet, r: row.before.r, c: row.before.c },
      after: row.after && { sheet: row.after.sheet, r: row.after.r, c: row.after.c },
    })),
  );
  const traced = performance.now();
  console.log(`\n== ${name} (diff ${elapsed(started, diffed)}, trace ${elapsed(diffed, traced)})`);
  for (const row of rows) {
    if (!row.changed) {
      console.log(`  ${row.label}: unchanged`);
      continue;
    }
    const listed = (drivers.get(row.id) ?? [])
      .map((driver) => `${driver.kind}:${driver.label ?? ''}@${driver.sheet}!${driver.range}`)
      .join(' | ');
    console.log(`  ${row.label} ${row.deltaText}: ${listed || 'NO DRIVERS'}`);
  }
}
