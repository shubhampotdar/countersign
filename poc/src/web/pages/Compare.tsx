import { useEffect, useRef, useState } from 'react';
import { ArrowLeftRight, FileSpreadsheet, FileText, Loader2, RotateCcw, Upload, Wand2, Lock } from 'lucide-react';
import { api } from '../api';
import { useCrumbs } from '../App';
import { ErrorBox, fmtBytes } from '../components/ui';
import { XlsxDiffView } from '../components/XlsxDiff';
import { DocDiffView } from '../components/DocDiff';

/**
 * The single-person on-ramp: drop two copies of a file you already have and
 * see what changed. Files are compared in memory on this machine and never stored.
 */
export function ComparePage() {
  useCrumbs([{ label: 'Compare two files' }]);
  const [a, setA] = useState<File | null>(null);
  const [b, setB] = useState<File | null>(null);
  const [result, setResult] = useState<any>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (!a || !b) return;
    let live = true;
    setBusy(true); setError(null); setResult(null);
    const form = new FormData();
    form.append('a', a); form.append('b', b);
    api('/compare', { form }).then((r) => { if (live) setResult(r); }).catch((e) => { if (live) setError(e.message); }).finally(() => { if (live) setBusy(false); });
    return () => { live = false; };
  }, [a, b]);

  const dropBoth = (files: FileList | File[]) => {
    const list = [...files].filter((f) => /\.(xlsx|docx)$/i.test(f.name));
    if (list.length >= 2) {
      const [x, y] = list.slice(0, 2).sort((p, q) => p.lastModified - q.lastModified);
      setA(x); setB(y);
      return true;
    }
    return false;
  };
  const sample = async (kind: 'xlsx' | 'docx') => {
    const names = kind === 'xlsx'
      ? ['Harbor Way Model - as sent.xlsx', 'Harbor Way Model - edited.xlsx']
      : ['Office Lease - as sent to tenant.docx', 'Office Lease - tenant comments.docx'];
    const files = await Promise.all(names.map(async (n) => new File([await (await fetch(`/api/demo-files/${encodeURIComponent(n)}`)).blob()], n)));
    setA(files[0]); setB(files[1]);
  };
  const reset = () => { setA(null); setB(null); setResult(null); setError(null); };

  return (
    <div className={`page ${result ? 'wide' : ''}`}>
      <div className="ph" style={{ marginBottom: 14 }}>
        <div className="grow">
          <h1>Compare two files</h1>
          <div className="sub">Two versions of the same workbook or document: see exactly which inputs, formulas and clauses changed, and what only recalculated. No workspace or sign-up needed.</div>
        </div>
        {(a || b) && (
          <div className="actions">
            <button className="btn" disabled={!a || !b} onClick={() => { setA(b); setB(a); }}><ArrowLeftRight size={15} /> Swap</button>
            <button className="btn" onClick={reset}><RotateCcw size={15} /> Start over</button>
          </div>
        )}
      </div>
      <div className="compare-zones">
        <Zone label="Earlier version" file={a} onFile={setA} onMany={dropBoth} testId="compare-a" />
        <div className="compare-arrow">→</div>
        <Zone label="Later version" file={b} onFile={setB} onMany={dropBoth} testId="compare-b" />
      </div>
      {!a && !b && (
        <div className="row mt small muted" style={{ flexWrap: 'wrap' }}>
          <Lock size={13} /> Files are compared in memory and are not stored. Tip: drop both files at once on either box.
          <span className="grow" />
          <button className="btn sm" onClick={() => sample('xlsx')} data-testid="sample-xlsx"><Wand2 size={13} /> Try two sample workbooks</button>
          <button className="btn sm" onClick={() => sample('docx')} data-testid="sample-docx"><Wand2 size={13} /> Try two sample documents</button>
        </div>
      )}
      {busy && <div className="empty row" style={{ justifyContent: 'center' }}><Loader2 size={16} className="spin" /> Comparing…</div>}
      {error && <div className="mt"><ErrorBox error={error} /></div>}
      {result && (
        <div className="mt" data-testid="compare-result">
          <div className="card mb">
            <div className="card-b row" style={{ flexWrap: 'wrap' }}>
              {result.kind === 'xlsx' ? <FileSpreadsheet size={18} color="#1d7a45" /> : <FileText size={18} color="#2f5cb5" />}
              <b style={{ fontSize: 15 }} data-testid="compare-summary">{result.diff.summary}</b>
              <span className="grow" />
              <span className="small muted">{result.names.a} → {result.names.b} · compared in {result.ms} ms · nothing stored</span>
            </div>
          </div>
          {result.kind === 'xlsx'
            ? <XlsxDiffView diff={result.diff} before={result.before} after={result.after} />
            : <DocDiffView diff={result.diff} before={result.before} after={result.after} />}
        </div>
      )}
    </div>
  );
}

function Zone({ label, file, onFile, onMany, testId }: { label: string; file: File | null; onFile: (f: File) => void; onMany: (f: FileList) => boolean; testId: string }) {
  const input = useRef<HTMLInputElement>(null);
  const [over, setOver] = useState(false);
  return (
    <div
      className={`dropzone compare-zone ${over ? 'over' : ''} ${file ? 'has' : ''}`}
      onClick={() => input.current?.click()}
      onDragOver={(e) => { e.preventDefault(); setOver(true); }}
      onDragLeave={() => setOver(false)}
      onDrop={(e) => { e.preventDefault(); setOver(false); if (!onMany(e.dataTransfer.files) && e.dataTransfer.files[0]) onFile(e.dataTransfer.files[0]); }}
    >
      <div className="tiny bold muted" style={{ letterSpacing: '0.05em', textTransform: 'uppercase' }}>{label}</div>
      {file ? (
        <div className="mt-sm"><b style={{ color: 'var(--text)' }}>{file.name}</b><div className="small">{fmtBytes(file.size)}</div></div>
      ) : (
        <div className="mt-sm"><Upload size={20} /><div>Drop an .xlsx or .docx here, or click to choose</div></div>
      )}
      <input ref={input} type="file" accept=".xlsx,.docx" hidden multiple data-testid={testId}
        onChange={(e) => { if (e.target.files && !onMany(e.target.files) && e.target.files[0]) onFile(e.target.files[0]); e.target.value = ''; }} />
    </div>
  );
}
