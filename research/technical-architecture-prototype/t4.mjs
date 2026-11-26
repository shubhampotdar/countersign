import { baseData, mk, extract, COLS } from './model.mjs';
import { diffSheets, a1 } from './sdiff.mjs';
const base = mk(baseData());
const v = mk(baseData());
// a. insert row at index 4 (new row 5 "Discounts")
v.addRows(0,[4,1]);
// b. insert column at index 7 (new H)
v.addColumns(0,[7,1]);
const cols2 = COLS; // after insert: B..N months (13), O total
v.setCellContents({sheet:0,row:4,col:0}, [['Discounts', ...cols2.slice(1,14).map(c=>`=${c}4*0.05`), '=SUM(B5:N5)']]);
// fill new column H like Excel copy of G
v.setCellContents({sheet:0,row:0,col:7}, [['=EDATE(G1,1)'],[155],['=G3*(1+$B$21)'],['=H2*H3'],['=H4*0.05'],['=H4*$B$22'],['=H4-H6'],[200],['=H7-H8'],[null],['=H9/H4']]);
// c. input change C2
v.setCellContents({sheet:0,row:1,col:2}, [[130]]);
// d. formula change EBITDA col E (row index 8 now)
v.setCellContents({sheet:0,row:8,col:4}, [['=E7-E8*1.1']]);
// e. growth 0.02 -> 0.03 (row index 20 now)
v.setCellContents({sheet:0,row:20,col:1}, [[0.03]]);
const B = extract(base), N = extract(v);
console.log('base N4:', B.cells.get('3,13'), ' new O4:', N.cells.get('3,14'), ' new I3:', N.cells.get('2,8'));
const t0=Date.now(); const d = diffSheets(B,N); console.log('ms', Date.now()-t0);
console.log('cols inserted:', d.colsInserted.map(j=>COLS[j]), 'deleted:', d.colsDeleted.map(j=>COLS[j]));
console.log('rows inserted:', d.rowsInserted.map(i=>i+1), 'deleted:', d.rowsDeleted.map(i=>i+1));
const by = {}; for (const c of d.changes) (by[c.kind] ||= []).push(c);
for (const k of Object.keys(by)) console.log(k, by[k].length, k==='recalc'? '' : by[k].slice(0,8).map(c=>`${a1(c.nr,c.nc)}: ${c.before??''} -> ${c.after??''}`).join(' ; '));
