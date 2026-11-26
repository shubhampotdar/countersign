import { buildFund, baseFundConfig } from '../lib/fund';
import { parseXlsx } from '../../src/engine/xlsx/parse';

const buf = await buildFund(baseFundConfig());
const m = await parseXlsx(buf);
let formulas = 0, errors = 0;
for (const s of m.sheets) {
  let f = 0;
  for (const c of Object.values(s.cells)) if (c.formula) {
    f++; formulas++;
    if (c.value && typeof c.value === 'object' && 'error' in c.value) { errors++; if (errors < 8) console.log('ERR', s.name, c.r, c.c, c.formula, c.value); }
  }
  console.log(s.name.padEnd(16), `${s.rowCount}x${s.colCount}`, 'formulas', f);
}
console.log({ formulas, errors });
const sum = m.sheets.find((s) => s.name === 'Summary')!;
for (let r = 4; r <= 19; r++) { const a = sum.cells[`${r}:1`], b = sum.cells[`${r}:2`]; if (a) console.log(String(a.value).padEnd(40), b?.text ?? ''); }
