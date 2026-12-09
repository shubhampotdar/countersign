import * as fx from '@borgar/fx';
import { diffArrays } from 'diff';
export const a1 = (r,c)=> fx.toCol(c)+(r+1);
const isRef = t => t.type==='range' || t.type==='range_beam';
const tokCache = new Map();
const toks = f => { let t=tokCache.get(f); if(!t){ t=fx.tokenize(f,{mergeRefs:true}); tokCache.set(f,t);} return t; };
export const skeleton = f => toks(f).map(t=> isRef(t)? 'REF' : (t.type==='whitespace'?'':String(t.value).toUpperCase())).join('');
export const coarse = c => !c? '' : c.f? 'F|'+skeleton(c.f) : 'C|'+typeof c.v+'|'+c.v;
const bag = arr => { const m=new Map(); for (const s of arr) if (s!=='') m.set(s,(m.get(s)||0)+1); return m; };
const dice = (a,b)=>{ let na=0, nb=0, inter=0; for (const v of a.values()) na+=v; for (const v of b.values()) nb+=v; if(!na&&!nb) return 1; for (const [k,v] of a) inter+=Math.min(v,b.get(k)||0); return 2*inter/(na+nb); };
// order-preserving alignment maximising total similarity; pairs need sim>=thr
export function alignBySim(n, m, sim, thr=0.5){
  const S = Array.from({length:n+1},()=>new Float64Array(m+1)); const P = Array.from({length:n+1},()=>new Uint8Array(m+1));
  for (let i=1;i<=n;i++) for (let j=1;j<=m;j++){ let best=S[i-1][j], p=1; if (S[i][j-1]>best){best=S[i][j-1];p=2;} const s=sim(i-1,j-1); if (s>=thr && S[i-1][j-1]+s>best){best=S[i-1][j-1]+s;p=3;} S[i][j]=best; P[i][j]=p; }
  const pairs=[]; let i=n,j=m; while(i>0&&j>0){ const p=P[i][j]; if(p===3){pairs.push([i-1,j-1]);i--;j--;} else if(p===1) i--; else j--; } return pairs.reverse();
}
export function diffSheets(B,N){
  const cell=(S,r,c)=>S.cells.get(r+','+c);
  // 1. columns: bags of coarse signatures (+ values as tie-break)
  const colBag=(S,j,fn)=>{ const a=[]; for(let i=0;i<S.nr;i++){ const c=cell(S,i,j); if(c) a.push(fn(c)); } return bag(a); };
  const bc=[...Array(B.nc).keys()].map(j=>[colBag(B,j,coarse), colBag(B,j,c=>'V|'+c.v)]);
  const ncb=[...Array(N.nc).keys()].map(j=>[colBag(N,j,coarse), colBag(N,j,c=>'V|'+c.v)]);
  const colPairs = alignBySim(B.nc,N.nc,(i,j)=>0.8*dice(bc[i][0],ncb[j][0])+0.2*dice(bc[i][1],ncb[j][1]));
  const colMap=new Map(colPairs); const colRev=new Map(colPairs.map(([a,b])=>[b,a]));
  // 2. rows: exact hash over matched columns, LCS, then similarity pairing inside gaps
  const rowSigs=(S,i,side)=>colPairs.map(p=>coarse(cell(S,i,p[side])));
  const bs=[...Array(B.nr).keys()].map(i=>rowSigs(B,i,0)), ns=[...Array(N.nr).keys()].map(i=>rowSigs(N,i,1));
  const bh=bs.map(s=>s.join('\u0001')), nh=ns.map(s=>s.join('\u0001'));
  const parts=diffArrays(bh,nh); const rowPairs=[]; let bi=0, ni=0;
  const rowSim=(i,j)=>{ let n=0,e=0; for(let k=0;k<colPairs.length;k++){ const x=bs[i][k], y=ns[j][k]; if(x===''&&y==='') continue; n++; if(x===y) e++; } return n? e/n : 1; };
  for (let k=0;k<parts.length;k++){ const p=parts[k];
    if(!p.added&&!p.removed){ for(let x=0;x<p.count;x++) rowPairs.push([bi++,ni++]); continue; }
    let del=0, add=0; while(k<parts.length && (parts[k].added||parts[k].removed)){ if(parts[k].removed) del+=parts[k].count; else add+=parts[k].count; k++; } k--;
    for (const [x,y] of alignBySim(del,add,(i,j)=>rowSim(bi+i,ni+j))) rowPairs.push([bi+x,ni+y]);
    bi+=del; ni+=add; }
  const rowMap=new Map(rowPairs);
  const matchedB=new Set(rowPairs.map(p=>p[0])), matchedN=new Set(rowPairs.map(p=>p[1]));
  const out={ colsInserted:[...Array(N.nc).keys()].filter(j=>!colRev.has(j)), colsDeleted:[...Array(B.nc).keys()].filter(j=>!colMap.has(j)),
    rowsInserted:[...Array(N.nr).keys()].filter(i=>!matchedN.has(i)), rowsDeleted:[...Array(B.nr).keys()].filter(i=>!matchedB.has(i)), changes:[], rowMap, colMap };
  // 3. cells
  const mapIdx=(map,max,i,edge)=>{ if(i==null) return null; if(map.has(i)) return map.get(i); if(edge==='lo'){ for(let k=i+1;k<max;k++) if(map.has(k)) return map.get(k);} if(edge==='hi'){ for(let k=i-1;k>=0;k--) if(map.has(k)) return map.get(k);} return undefined; };
  const sameFormula=(bf,nf)=>{ const a=toks(bf), b=toks(nf); if(a.length!==b.length) return false;
    for(let k=0;k<a.length;k++){ const x=a[k], y=b[k];
      if(isRef(x)&&isRef(y)){ const rx=fx.parseA1Ref(x.value), ry=fx.parseA1Ref(y.value); if(!rx||!ry) return false; if(JSON.stringify(rx.context)!==JSON.stringify(ry.context)) return false; if (rx.context.length) { if (x.value!==y.value) return false; continue; }
        const single = rx.range.top===rx.range.bottom && rx.range.left===rx.range.right; const R=rx.range, Q=ry.range;
        const m={ top:mapIdx(rowMap,B.nr,R.top,single?null:'lo'), bottom:mapIdx(rowMap,B.nr,R.bottom,single?null:'hi'), left:mapIdx(colMap,B.nc,R.left,single?null:'lo'), right:mapIdx(colMap,B.nc,R.right,single?null:'hi') };
        for (const e of ['top','bottom','left','right']) if (m[e]!==Q[e] || R['$'+e]!==Q['$'+e]) return false;
      } else if (x.type!==y.type || String(x.value).toUpperCase()!==String(y.value).toUpperCase()) return false; }
    return true; };
  const numEq=(a,b)=> a===b || (typeof a==='number'&&typeof b==='number'&&Math.abs(a-b)<=1e-12*Math.max(Math.abs(a),Math.abs(b)));
  for (const [br,nr] of rowPairs) for (const [bcI,ncI] of colPairs){ const x=cell(B,br,bcI), y=cell(N,nr,ncI); if(!x&&!y) continue; const push=(kind)=>out.changes.push({kind,br,bc:bcI,nr,nc:ncI,before:x&&(x.f||x.v),after:y&&(y.f||y.v)});
    if(!x) push('cell-added'); else if(!y) push('cell-removed');
    else if(x.f&&y.f){ if(!sameFormula(x.f,y.f)) push('formula'); else if(!numEq(x.v,y.v)) push('recalc'); else if (x.f!==y.f) push('auto-adjusted'); }
    else if(!x.f&&!y.f){ if(!numEq(x.v,y.v)) push('input'); }
    else push(x.f?'hardcode-over-formula':'formula-over-constant'); }
  return out;
}
