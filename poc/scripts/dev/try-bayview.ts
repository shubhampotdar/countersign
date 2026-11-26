import { buildBayview, baseConfig } from '../lib/bayview';
import { parseXlsx } from '../../src/engine/xlsx/parse';

const t0 = Date.now();
const buf = await buildBayview(baseConfig());
const t1 = Date.now();
const m = await parseXlsx(buf);
const t2 = Date.now();
let formulas = 0, cells = 0, errors = 0;
for (const s of m.sheets) {
  let f = 0;
  for (const c of Object.values(s.cells)) {
    cells++;
    if (c.formula) {
      f++; formulas++;
      if (c.value && typeof c.value === 'object' && 'error' in c.value) { errors++; if (errors < 10) console.log('ERR', s.name, c.r, c.c, c.formula, c.value); }
    }
  }
  console.log(s.name.padEnd(20), `${s.rowCount}x${s.colCount}`, 'formulas', f);
}
console.log({ cells, formulas, errors, buildMs: t1 - t0, parseMs: t2 - t1, bytes: buf.length });
const get = (sh: string, r: number, c: number) => m.sheets.find((s) => s.name === sh)!.cells[`${r}:${c}`];
for (let r = 4; r <= 27; r++) { const a = get('Summary', r, 1), b = get('Summary', r, 2); if (a) console.log(String(a.value).padEnd(40), b?.text, b?.formula ?? ''); }
