import * as fx from '@borgar/fx';
import { diff3Merge } from 'node-diff3';
import { diffSheets } from './sdiff.mjs';
const isRef = t => t.type==='range' || t.type==='range_beam';
function seqIds(n, map, prefix){ const rev=new Map([...map].map(([b,x])=>[x,b])); return [...Array(n).keys()].map(i=> rev.has(i)? 'b'+rev.get(i) : prefix+i); }
function mergeSeq(o, b, t, notes, what){ const out=[]; for (const blk of diff3Merge(o,b,t)){ if (blk.ok) out.push(...blk.ok); else { const c=blk.conflict; if (c.o.length===0){ out.push(...c.a, ...c.b.filter(x=>!c.a.includes(x))); notes.push({type:'insert-insert-order', what, ours:c.a, theirs:c.b}); } else { const keep=c.o.filter(x=>c.a.includes(x)&&c.b.includes(x)); out.push(...c.a.filter(x=>!c.o.includes(x)), ...keep, ...c.b.filter(x=>!c.o.includes(x))); notes.push({type:'structure-overlap', what, ours:c.a, base:c.o, theirs:c.b}); } } } return out; }
// identity form of a cell: constant, or formula with refs expressed as row/col ids
function ident(c, rowIds, colIds){ if(!c) return null; if(!c.f) return {k:'c', v:c.v};
  const parts = fx.tokenize(c.f,{mergeRefs:true}).map(t=>{ if(!isRef(t)) return {s:String(t.value)}; const r=fx.parseA1Ref(t.value); if(r.context.length) return {s:t.value}; const R=r.range;
    return {ref:{top:R.top==null?null:rowIds[R.top]??('?r'+R.top), bottom:R.bottom==null?null:rowIds[R.bottom]??('?r'+R.bottom), left:R.left==null?null:colIds[R.left]??('?c'+R.left), right:R.right==null?null:colIds[R.right]??('?c'+R.right), $top:R.$top,$bottom:R.$bottom,$left:R.$left,$right:R.$right}}; });
  return {k:'f', parts}; }
const key = x => x===null? 'null' : JSON.stringify(x);
export function merge3(B,O,T){
  const dO=diffSheets(B,O), dT=diffSheets(B,T); const notes=[], conflicts=[];
  const ids = { B:{r:[...Array(B.nr).keys()].map(i=>'b'+i), c:[...Array(B.nc).keys()].map(i=>'b'+i)}, O:{r:seqIds(O.nr,dO.rowMap,'o'), c:seqIds(O.nc,dO.colMap,'o')}, T:{r:seqIds(T.nr,dT.rowMap,'t'), c:seqIds(T.nc,dT.colMap,'t')} };
  const rows=mergeSeq(ids.O.r, ids.B.r, ids.T.r, notes,'rows'), cols=mergeSeq(ids.O.c, ids.B.c, ids.T.c, notes,'cols');
  const rIdx=new Map(rows.map((id,i)=>[id,i])), cIdx=new Map(cols.map((id,i)=>[id,i]));
  const side = (S,I)=>{ const m=new Map(); for (const [k,c] of S.cells){ const [r,cc]=k.split(',').map(Number); m.set(I.r[r]+'|'+I.c[cc], ident(c,I.r,I.c)); } return {m, rset:new Set(I.r), cset:new Set(I.c)}; };
  const sb=side(B,ids.B), so=side(O,ids.O), st=side(T,ids.T);
  const print = (x, where) => { if(!x) return null; if(x.k==='c') return x.v; return x.parts.map(p=>{ if(p.s!==undefined) return p.s; const R=p.ref; const g=(id,idx,edge)=> id==null? null : idx.has(id)? idx.get(id) : undefined; const range={top:g(R.top,rIdx),bottom:g(R.bottom,rIdx),left:g(R.left,cIdx),right:g(R.right,cIdx),$top:R.$top,$bottom:R.$bottom,$left:R.$left,$right:R.$right}; if([range.top,range.bottom,range.left,range.right].includes(undefined)){ conflicts.push({type:'C3 dangling-reference', where, ref:R}); return '#REF!'; } return fx.stringifyA1Ref({context:[],range}); }).join(''); };
  const data=[]; const allKeys=new Set([...sb.m.keys(),...so.m.keys(),...st.m.keys()]);
  for (const k of allKeys){ const [rid,cid]=k.split('|'); const b=sb.m.get(k)??null; let o=so.m.get(k)??null, t=st.m.get(k)??null;
    const oGone=sb.rset.has(rid)&&!so.rset.has(rid) || sb.cset.has(cid)&&!so.cset.has(cid), tGone=sb.rset.has(rid)&&!st.rset.has(rid) || sb.cset.has(cid)&&!st.cset.has(cid);
    if(!rIdx.has(rid)||!cIdx.has(cid)){ // row/col deleted in merged result
      if (oGone && key(t)!==key(b)) conflicts.push({type:'C2 delete-vs-modify', where:k, theirs:t});
      if (tGone && key(o)!==key(b)) conflicts.push({type:'C2 delete-vs-modify', where:k, ours:o}); continue; }
    let res; const kb=key(b), ko=key(o), kt=key(t);
    if (ko===kt) res=o; else if (ko===kb) res=t; else if (kt===kb) res=o; else { conflicts.push({type:'C1 cell-content', where:k, base:b, ours:o, theirs:t}); res=o; }
    const r=rIdx.get(rid), c=cIdx.get(cid); const val=print(res,k); if(val!==null){ (data[r] ||= [])[c]=val; } }
  for (let i=0;i<rows.length;i++){ data[i] ||= []; for (let j=0;j<cols.length;j++) if (data[i][j]===undefined) data[i][j]=null; }
  return {data, notes, conflicts, rows, cols};
}
