import { HyperFormula } from 'hyperformula';
export const COLS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('');
export function baseData(){
  const months = COLS.slice(1,13); // B..M
  const row = (label, fn, total) => [label, ...months.map((c,i)=>fn(c,i, i? months[i-1]:null)), total];
  const d = [];
  d[0] = row('Line', (c,i,p)=> i? `=EDATE(${p}1,1)` : 45658, 'Total');
  d[1] = row('Units', (c,i)=> 100+i*10, '=SUM(B2:M2)');
  d[2] = row('Price', (c,i,p)=> i? `=${p}3*(1+$B$20)` : 10, '=AVERAGE(B3:M3)');
  d[3] = row('Revenue', (c)=> `=${c}2*${c}3`, '=SUM(B4:M4)');
  d[4] = row('COGS', (c)=> `=${c}4*$B$21`, '=SUM(B5:M5)');
  d[5] = row('Gross profit', (c)=> `=${c}4-${c}5`, '=SUM(B6:M6)');
  d[6] = row('Opex', ()=> 200, '=SUM(B7:M7)');
  d[7] = row('EBITDA', (c)=> `=${c}6-${c}7`, '=SUM(B8:M8)');
  d[8] = [];
  d[9] = row('Margin', (c)=> `=${c}8/${c}4`, '=N8/N4');
  for (let i=10;i<19;i++) d[i]=[];
  d[19] = ['Growth', 0.02];
  d[20] = ['COGS %', 0.4];
  return d;
}
export function mk(data){ return HyperFormula.buildFromSheets({Model: data.map(r=>r.slice())}, {licenseKey:'gpl-v3'}); }
export function extract(hf){
  const ser = hf.getSheetSerialized(0), vals = hf.getSheetValues(0);
  const cells = new Map(); let nr = ser.length, nc = 0;
  ser.forEach((r,i)=> r.forEach((raw,j)=>{ if (raw===null||raw===undefined||raw==='') return; nc=Math.max(nc,j+1);
    const isF = typeof raw==='string' && raw.startsWith('='); const v = vals[i][j];
    cells.set(i+','+j, isF? {f: raw, v: (v&&typeof v==='object')? '#'+v.value : v} : {v: raw}); }));
  return {nr, nc, cells};
}
