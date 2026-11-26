/** Dev check: the seeded conflict scenario and merges of structural change requests behind Main. */
import { baseConfig, buildBayview } from '../lib/bayview';
import { bayview as B } from '../lib/scenarios';
import { engineFor } from '../../src/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';

const eng = engineFor('xlsx');
const v1 = baseConfig();
const m1 = B.estoppels(v1), m2 = B.tidy(m1), m3 = B.floating(m2);
const [bv1, bm3] = await Promise.all([buildBayview(v1), buildBayview(m3)]);

async function tryMerge(name: string, base: Buffer, main: Buffer, branch: Buffer, pick?: (c: any) => string) {
  const [mb, mm, mh] = await Promise.all([parseXlsx(base), parseXlsx(main), parseXlsx(branch)]);
  let t0 = performance.now();
  let res = eng.merge(mb, mm, mh, {});
  console.log(`\n== ${name}: ${res.conflicts.length} conflicts (${(performance.now() - t0).toFixed(0)} ms)`);
  for (const c of res.conflicts) console.log(`   [${c.kind}] ${c.sheet} ${c.location} ${c.label ?? ''} | main=${c.main?.formula ? '=' + c.main.formula : c.main?.text} branch=${c.branch?.formula ? '=' + c.branch.formula : c.branch?.text} | options ${c.options.map((o: any) => o.key).join('/')}`);
  const resolutions: Record<string, string> = {};
  for (const c of res.conflicts) resolutions[c.id] = pick ? pick(c) : c.options[0].key;
  t0 = performance.now();
  res = eng.merge(mb, mm, mh, resolutions);
  const out = await res.write({ base, main, branch });
  const merged = await parseXlsx(out.buffer);
  const sc = res.selfCheck(merged);
  console.log(`   writer=${out.writer} ${out.reason ?? ''} notices=${JSON.stringify(out.notices)} (${(performance.now() - t0).toFixed(0)} ms)`);
  console.log(`   self-check: ${sc ? JSON.stringify(sc).slice(0, 400) : 'n/a'}`);
  return merged;
}

const merged = await tryMerge('H lender term sheet (base v1, main m3)', bv1, bm3, await buildBayview(B.lenderTermSheet(v1)), (c) => (c.kind === 'row-delete-edit' ? 'delete' : 'branch'));
const cp = merged.sheets.find((s) => s.name === 'Capital Plan');
console.log('   roof budget on Capital Plan:', cp?.cells['6:5']?.text, ' sheets:', merged.sheets.map((s) => s.name).join(', '));
// a column change request merged after Main moved (exit fix merged first)
const mExit = await buildBayview(B.exitFix(m3));
await tryMerge('E credit column after exit fix', bm3, mExit, await buildBayview(B.creditColumn(m3)));
await tryMerge('G everything after exit fix', bm3, mExit, await buildBayview(B.everything(m3)));
await tryMerge('D formatting after exit fix', bm3, mExit, await buildBayview(B.formatting(m3)));
await tryMerge('A growth after exit fix', bm3, mExit, await buildBayview(B.growthSchedule(m3)));
