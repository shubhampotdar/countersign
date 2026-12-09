/**
 * Runs the engine's three-way merge on the seeded Bayview scenarios: the lender
 * term sheet that conflicts with Main, and structural change requests merged
 * after Main moved on. Prints each conflict, the writer used, and the
 * self-check of the written file, with timings.
 *
 *   npx tsx scripts/dev/merge-scenarios.ts
 */
import {
  cellKey,
  engineFor,
  parseXlsx,
  type MergeConflict,
  type WorkbookModel,
} from '../../src/engine';
import { baseConfig, buildBayview, type BayviewConfig } from '../lib/bayview';
import { bayview } from '../lib/scenarios';

const xlsx = engineFor('xlsx');
const SELF_CHECK_LENGTH = 400;

const elapsed = (since: number): string => `${(performance.now() - since).toFixed(0)} ms`;

function sideText(side: MergeConflict['main']): string | undefined {
  return side?.formula ? `=${side.formula}` : side?.text;
}

/**
 * Merges `branch` into `main` from `base`, taking `decide`'s choice on each
 * conflict (the first option when there is none), and returns the merged workbook.
 */
async function merge(
  name: string,
  base: Buffer,
  main: Buffer,
  branch: Buffer,
  decide?: (conflict: MergeConflict) => string,
): Promise<WorkbookModel> {
  const [baseModel, mainModel, branchModel] = await Promise.all([
    parseXlsx(base),
    parseXlsx(main),
    parseXlsx(branch),
  ]);
  let started = performance.now();
  const undecided = xlsx.merge(baseModel, mainModel, branchModel, {});
  console.log(`\n== ${name}: ${undecided.conflicts.length} conflicts (${elapsed(started)})`);
  const resolutions: Record<string, string> = {};
  for (const conflict of undecided.conflicts) {
    const options = conflict.options.map((option) => option.key).join('/');
    console.log(
      `   [${conflict.kind}] ${conflict.sheet} ${conflict.location} ${conflict.label ?? ''} | main=${sideText(conflict.main)} branch=${sideText(conflict.branch)} | options ${options}`,
    );
    resolutions[conflict.id] = decide ? decide(conflict) : conflict.options[0].key;
  }
  started = performance.now();
  const decided = xlsx.merge(baseModel, mainModel, branchModel, resolutions);
  const written = await decided.write({ base, main, branch });
  const merged = await parseXlsx(written.buffer);
  const selfCheck = decided.selfCheck(merged);
  console.log(
    `   writer=${written.writer} ${written.reason ?? ''} notices=${JSON.stringify(written.notices)} (${elapsed(started)})`,
  );
  const selfCheckText = selfCheck ? JSON.stringify(selfCheck).slice(0, SELF_CHECK_LENGTH) : 'n/a';
  console.log(`   self-check: ${selfCheckText}`);
  return merged;
}

const v1 = baseConfig();
const m3 = bayview.floating(bayview.tidy(bayview.estoppels(v1)));
const [v1Workbook, m3Workbook] = await Promise.all([buildBayview(v1), buildBayview(m3)]);

const lenderMerged = await merge(
  'H lender term sheet (base v1, main m3)',
  v1Workbook,
  m3Workbook,
  await buildBayview(bayview.lenderTermSheet(v1)),
  (conflict) => (conflict.kind === 'row-delete-edit' ? 'delete' : 'branch'),
);
const capitalPlan = lenderMerged.sheets.find((sheet) => sheet.name === 'Capital Plan');
console.log(
  '   roof budget on Capital Plan:',
  capitalPlan?.cells[cellKey(6, 5)]?.text,
  ' sheets:',
  lenderMerged.sheets.map((sheet) => sheet.name).join(', '),
);

// change requests merged after Main moved on (the exit fix merged first)
const afterExitFix = await buildBayview(bayview.exitFix(m3));
const behindMain: Array<[string, BayviewConfig]> = [
  ['E credit column after exit fix', bayview.creditColumn(m3)],
  ['G everything after exit fix', bayview.everything(m3)],
  ['D formatting after exit fix', bayview.formatting(m3)],
  ['A growth after exit fix', bayview.growthSchedule(m3)],
];
for (const [name, config] of behindMain) {
  await merge(name, m3Workbook, afterExitFix, await buildBayview(config));
}
