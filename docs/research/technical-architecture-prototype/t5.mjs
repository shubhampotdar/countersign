import { baseData, mk, extract, COLS } from './model.mjs';
import { merge3 } from './smerge.mjs';
const theirsOps = v => { v.addRows(0,[4,1]); v.addColumns(0,[7,1]);
  v.setCellContents({sheet:0,row:4,col:0}, [['Discounts', ...COLS.slice(1,14).map(c=>`=${c}4*0.05`), '=SUM(B5:N5)']]);
  v.setCellContents({sheet:0,row:0,col:7}, [['=EDATE(G1,1)'],[155],['=G3*(1+$B$21)'],['=H2*H3'],['=H4*0.05'],['=H4*$B$22'],['=H4-H6'],[200],['=H7-H8'],[null],['=H9/H4']]);
  v.setCellContents({sheet:0,row:20,col:1}, [[0.03]]); };
const base=mk(baseData());
const ours=mk(baseData()); ours.setCellContents({sheet:0,row:1,col:2},[[130]]); ours.setCellContents({sheet:0,row:7,col:4},[['=E6-E7*1.1']]);
const theirs=mk(baseData()); theirsOps(theirs);
const expected=mk(baseData()); expected.setCellContents({sheet:0,row:1,col:2},[[130]]); expected.setCellContents({sheet:0,row:7,col:4},[['=E6-E7*1.1']]); theirsOps(expected);
const norm = a => a.map(r=>{ r=r.map(x=>x===undefined||x===''?null:x); while(r.length&&r[r.length-1]===null) r.pop(); return r; });
function run(name,B,O,T,exp){ const m=merge3(extract(B),extract(O),extract(T)); console.log('==',name,'conflicts:',m.conflicts.length,'notes:',m.notes.length);
  for (const c of m.conflicts.slice(0,6)) console.log('  ', JSON.stringify(c).slice(0,260)); for (const n of m.notes) console.log('  note', JSON.stringify(n));
  if (exp){ const got=norm(m.data), want=norm(exp.getSheetSerialized(0)); let bad=0; for (let i=0;i<Math.max(got.length,want.length);i++) for (let j=0;j<Math.max((got[i]||[]).length,(want[i]||[]).length);j++){ const g=(got[i]||[])[j]??null, w=(want[i]||[])[j]??null; if (g!==w && !(typeof g==='string'&&typeof w==='string'&&g.replace(/\s/g,'')===w.replace(/\s/g,''))){ if(bad<8) console.log('   MISMATCH',COLS[j]+(i+1),'got',g,'want',w); bad++; } }
    console.log('  formulas/constants identical to expected:', bad===0, '(mismatches', bad+')');
    const hm=mk(m.data); const gv=hm.getSheetValues(0), wv=exp.getSheetValues(0); let vb=0; wv.forEach((r,i)=>r.forEach((x,j)=>{ const y=(gv[i]||[])[j]; if (typeof x==='number'? Math.abs(x-y)>1e-9 : (x??null)!==(y??null) && typeof x!=='object') vb++; })); console.log('  recalculated values identical:', vb===0, 'EBITDA total:', gv[8][14], 'vs', wv[8][14]); }
  return m; }
run('clean merge', base, ours, theirs, expected);
// conflict (i): both change C2
const t2=mk(baseData()); theirsOps(t2); t2.setCellContents({sheet:0,row:1,col:2},[[140]]);
run('both edit C2', base, ours, t2);
// conflict (ii): theirs deletes Opex row (index 6), ours edits D7
const o3=mk(baseData()); o3.setCellContents({sheet:0,row:6,col:3},[[250]]);
const t3=mk(baseData()); t3.removeRows(0,[6,1]);
run('delete vs modify', base, o3, t3);
// conflict (iii): theirs deletes row 9 (blank, index 8) + Margin row (index 9); ours adds new formula referencing Margin row B10
const o4=mk(baseData()); o4.setCellContents({sheet:0,row:11,col:0},[['Check','=B10*2']]);
const t4=mk(baseData()); t4.removeRows(0,[9,1]);
run('dangling ref', base, o4, t4);
// (iv) both insert a row at same place
const o5=mk(baseData()); o5.addRows(0,[4,1]); o5.setCellContents({sheet:0,row:4,col:0},[['Returns','=B4*0.01']]);
run('insert/insert same anchor', base, o5, theirs);
