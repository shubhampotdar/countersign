/** Dev check: diff every seeded scenario pair and print what the engine reports, with timings. */
import { baseConfig, buildBayview } from '../lib/bayview';
import { baseFundConfig, buildFund } from '../lib/fund';
import { bayview as B, fund as F } from '../lib/scenarios';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';

const only = process.argv[2];
async function show(name: string, a: Buffer, b: Buffer, verbose = false) {
  if (only && !name.includes(only)) return;
  const [ma, mb] = await Promise.all([parseXlsx(a), parseXlsx(b)]);
  const t0 = performance.now();
  const d = diffWorkbooks(ma, mb);
  const ms = performance.now() - t0;
  console.log(`\n== ${name}  (${ms.toFixed(0)} ms)\n   ${d.summary}`);
  for (const s of d.sheets) {
    if (s.status === 'unchanged') continue;
    const c = s.counts;
    const kinds = Object.entries(c).filter(([, v]) => v).map(([k, v]) => `${k}=${v}`).join(' ');
    console.log(`   ${s.status.padEnd(9)} ${(s.oldName ?? '') + (s.newName && s.newName !== s.oldName ? ' -> ' + s.newName : '')}  ${kinds}`);
    for (const st of s.structural) console.log(`       ${st.kind} ${st.index} ${st.label ?? ''}`);
    const nonRecalc = s.changes.filter((x) => x.type !== 'recalc');
    for (const ch of nonRecalc.slice(0, verbose ? 400 : 6)) console.log(`       ${ch.type}${ch.hardcoded ? '(hardcoded)' : ''} ${ch.newAddr} ${ch.label ?? ''} | ${ch.before?.formula ?? ch.before?.text ?? ''} -> ${ch.after?.formula ?? ch.after?.text ?? ''}`);
    if (nonRecalc.length > (verbose ? 400 : 6)) console.log(`       ... ${nonRecalc.length - 6} more`);
  }
}

const v = process.argv.includes('-v');
const t = performance.now();
const v1 = baseConfig();
const m1 = B.estoppels(v1), m2 = B.tidy(m1), m3 = B.floating(m2);
const bufs = new Map<string, Buffer>();
const build = async (k: string, c: typeof v1) => { if (!bufs.has(k)) bufs.set(k, await buildBayview(c)); return bufs.get(k)!; };
await show('M1 estoppels', await build('v1', v1), await build('m1', m1), v);
await show('M2 tidy', await build('m1', m1), await build('m2', m2), v);
await show('M3 floating', await build('m2', m2), await build('m3', m3), v);
await show('A growth schedule', await build('m3', m3), await buildBayview(B.growthSchedule(m3)), v);
await show('B exit fix', await build('m3', m3), await buildBayview(B.exitFix(m3)), v);
await show('C hardcode opex', await build('m3', m3), await buildBayview(B.hardcodeOpex(m3)), v);
await show('D formatting', await build('m3', m3), await buildBayview(B.formatting(m3)), v);
await show('E credit column', await build('m3', m3), await buildBayview(B.creditColumn(m3)), v);
await show('F expirations', await build('m3', m3), await buildBayview(B.expirations(m3)), v);
await show('G everything', await build('m3', m3), await buildBayview(B.everything(m3)), v);
await show('H lender (vs v1)', await build('v1', v1), await buildBayview(B.lenderTermSheet(v1)), v);
await show('since IC (v1 -> m3)', await build('v1', v1), await build('m3', m3), v);

const f1 = baseFundConfig(), f2 = F.september(f1);
const fb1 = await buildFund(f1), fb2 = await buildFund(f2);
await show('Fund september', fb1, fb2, v);
await show('Fund october reforecast', fb2, await buildFund(F.octoberReforecast(f2)), v);
await show('Fund lakeside', fb2, await buildFund(F.lakeside(f2)), v);
await show('Fund board layout', fb2, await buildFund(F.boardLayout(f2)), v);
console.log(`\ntotal ${(performance.now() - t).toFixed(0)} ms`);
