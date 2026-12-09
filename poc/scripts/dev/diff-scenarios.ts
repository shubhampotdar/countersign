/**
 * Builds every seeded scenario pair (Bayview, Fund II and the purchase
 * agreement) and prints what the engine's diff reports for each, with timings.
 *
 *   npx tsx scripts/dev/diff-scenarios.ts [name filter] [-v]
 */
import { diffDocs, diffWorkbooks, parseDocx, parseXlsx, type SheetDiff } from '../../src/engine';
import { baseConfig, buildBayview, type BayviewConfig } from '../lib/bayview';
import { baseFundConfig, buildFund } from '../lib/fund';
import { buildPsa, buyerComments, psaV1, sellerMarkup } from '../lib/psa';
import { bayview, fund } from '../lib/scenarios';

const args = process.argv.slice(2);
const verbose = args.includes('-v');
const filter = args.find((arg) => arg !== '-v');
/** Changes listed per sheet; -v lists up to the larger number. */
const LISTED_CHANGES = verbose ? 400 : 6;
const EXCERPT_LENGTH = 40;
const SEGMENTS_LENGTH = 120;

const elapsed = (since: number): string => `${(performance.now() - since).toFixed(0)} ms`;

function sheetHeading(sheet: SheetDiff): string {
  const renamed = sheet.newName && sheet.newName !== sheet.oldName;
  const name = renamed ? `${sheet.oldName ?? ''} -> ${sheet.newName}` : (sheet.oldName ?? '');
  const counts = Object.entries(sheet.counts)
    .filter(([, count]) => count)
    .map(([kind, count]) => `${kind}=${count}`)
    .join(' ');
  return `   ${sheet.status.padEnd(9)} ${name}  ${counts}`;
}

async function showWorkbooks(name: string, before: Buffer, after: Buffer): Promise<void> {
  if (filter && !name.includes(filter)) return;
  const [beforeModel, afterModel] = await Promise.all([parseXlsx(before), parseXlsx(after)]);
  const started = performance.now();
  const diff = diffWorkbooks(beforeModel, afterModel);
  console.log(`\n== ${name}  (${elapsed(started)})\n   ${diff.summary}`);
  for (const sheet of diff.sheets) {
    if (sheet.status === 'unchanged') continue;
    console.log(sheetHeading(sheet));
    for (const change of sheet.structural) {
      console.log(`       ${change.kind} ${change.index} ${change.label ?? ''}`);
    }
    const edits = sheet.changes.filter((change) => change.type !== 'recalc');
    for (const change of edits.slice(0, LISTED_CHANGES)) {
      const hardcoded = change.hardcoded ? '(hardcoded)' : '';
      const was = change.before?.formula ?? change.before?.text ?? '';
      const now = change.after?.formula ?? change.after?.text ?? '';
      console.log(
        `       ${change.type}${hardcoded} ${change.newAddr} ${change.label ?? ''} | ${was} -> ${now}`,
      );
    }
    if (edits.length > LISTED_CHANGES) {
      console.log(`       ... ${edits.length - LISTED_CHANGES} more`);
    }
  }
}

async function showDocuments(name: string, before: Buffer, after: Buffer): Promise<void> {
  if (filter && !name.includes(filter)) return;
  const [beforeModel, afterModel] = await Promise.all([parseDocx(before), parseDocx(after)]);
  const started = performance.now();
  const diff = diffDocs(beforeModel, afterModel);
  console.log(
    `\n== ${name}  (${elapsed(started)})\n   ${diff.summary} ${JSON.stringify(diff.counts)}`,
  );
  for (const block of diff.blocks) {
    if (block.status === 'same') continue;
    const segments = block.segments
      .filter((segment) => segment.op !== 'eq')
      .map((segment) => `${segment.op}:${segment.text.trim().slice(0, EXCERPT_LENGTH)}`)
      .join(' ')
      .slice(0, SEGMENTS_LENGTH);
    const move = block.move ? JSON.stringify(block.move) : '';
    console.log(`   ${block.status} ${move} | ${block.section} | ${segments}`);
  }
}

const started = performance.now();

// Bayview: the merged history on Main, then each open change request against Main v4 (m3)
const v1 = baseConfig();
const m1 = bayview.estoppels(v1);
const m2 = bayview.tidy(m1);
const m3 = bayview.floating(m2);
const built = new Map<BayviewConfig, Promise<Buffer>>();
const workbook = (config: BayviewConfig): Promise<Buffer> => {
  let buffer = built.get(config);
  if (!buffer) {
    buffer = buildBayview(config);
    built.set(config, buffer);
  }
  return buffer;
};
await showWorkbooks('M1 estoppels', await workbook(v1), await workbook(m1));
await showWorkbooks('M2 tidy', await workbook(m1), await workbook(m2));
await showWorkbooks('M3 floating', await workbook(m2), await workbook(m3));
const openRequests: Array<[string, BayviewConfig]> = [
  ['A growth schedule', bayview.growthSchedule(m3)],
  ['B exit fix', bayview.exitFix(m3)],
  ['C hardcode opex', bayview.hardcodeOpex(m3)],
  ['D formatting', bayview.formatting(m3)],
  ['E credit column', bayview.creditColumn(m3)],
  ['F expirations', bayview.expirations(m3)],
  ['G everything', bayview.everything(m3)],
];
for (const [name, config] of openRequests) {
  await showWorkbooks(name, await workbook(m3), await workbook(config));
}
await showWorkbooks(
  'H lender (vs v1)',
  await workbook(v1),
  await workbook(bayview.lenderTermSheet(v1)),
);
await showWorkbooks('since IC (v1 -> m3)', await workbook(v1), await workbook(m3));

// Fund II
const f1 = baseFundConfig();
const f2 = fund.september(f1);
const fundV1 = await buildFund(f1);
const fundV2 = await buildFund(f2);
await showWorkbooks('Fund september', fundV1, fundV2);
await showWorkbooks('Fund october reforecast', fundV2, await buildFund(fund.octoberReforecast(f2)));
await showWorkbooks('Fund lakeside', fundV2, await buildFund(fund.lakeside(f2)));
await showWorkbooks('Fund board layout', fundV2, await buildFund(fund.boardLayout(f2)));

// the purchase agreement
const p1 = psaV1();
const p2 = buyerComments(p1);
const p3 = sellerMarkup(p2);
await showDocuments('PSA buyer comments', await buildPsa(p1), await buildPsa(p2));
await showDocuments('PSA seller markup', await buildPsa(p2), await buildPsa(p3));

console.log(`\ntotal ${elapsed(started)}`);
