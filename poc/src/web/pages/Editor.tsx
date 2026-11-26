import { useEffect, useMemo, useRef, useState } from 'react';
import { Link, useNavigate, useParams } from 'react-router-dom';
import { ArrowLeft, Save, Rows3, Trash2, Undo2, Info } from 'lucide-react';
import type { CellModel, SheetModel, WorkbookModel } from '../../engine/xlsx/types';
import type { DocModel } from '../../engine/docx/parse';
import { T } from '../../shared/glossary';
import { api, useApi } from '../api';
import { useCrumbs } from '../App';
import { ErrorBox, Loading, plural, useToast } from '../components/ui';
import { Grid, a1, key, plainAxis, type Selection } from '../components/SheetGrid';
import { DocView } from '../components/DocDiff';

export function EditorPage() {
  const { id } = useParams();
  const { data: draft, error } = useApi<any>(`/drafts/${id}`);
  const { data: view } = useApi<any>(draft ? `/versions/${draft.head.id}/view` : null, [draft?.head.id]);
  useCrumbs(draft ? [
    { label: draft.workspace.name, to: `/w/${draft.workspace.id}` },
    { label: draft.file.name, to: `/f/${draft.file.id}` },
    { label: `${T.draft}: ${draft.draft.name}`, to: `/d/${draft.draft.id}` },
    { label: 'Edit' },
  ] : null);
  if (error) return <div className="page"><ErrorBox error={error} /></div>;
  if (!draft || !view) return <div className="page"><Loading /></div>;
  if (draft.draft.status !== 'active') return <div className="page"><ErrorBox error="This draft is no longer active." /></div>;
  return view.kind === 'xlsx'
    ? <SheetEditor draft={draft} model={view.model} />
    : <DocEditor draft={draft} model={view.model} />;
}

function rawInput(cell?: CellModel): string {
  if (!cell) return '';
  if (cell.formula) return `=${cell.formula}`;
  const v = cell.value;
  if (v === null) return '';
  if (typeof v === 'object') return 'date' in v ? v.date.slice(0, 10) : v.error;
  if (typeof v === 'number' && cell.numFmt?.includes('%')) return `${Math.round(v * 1e8) / 1e6}%`;
  return String(v);
}

type Op = { kind: 'insertRow' | 'deleteRow'; sheet: string; row: number };

function SheetEditor({ draft, model }: { draft: any; model: WorkbookModel }) {
  const nav = useNavigate();
  const toast = useToast();
  const [sheets, setSheets] = useState<SheetModel[]>(() => model.sheets.map((s) => ({ ...s, cells: { ...s.cells } })));
  const [si, setSi] = useState(0);
  const [sel, setSel] = useState<Selection | null>(null);
  const [edits, setEdits] = useState<Record<string, Record<string, string>>>({}); // sheet -> "r:c" -> input
  const [ops, setOps] = useState<Op[]>([]);
  const [text, setText] = useState('');
  const [message, setMessage] = useState('');
  const [busy, setBusy] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);
  const sheet = sheets[si];
  const sheetEdits = edits[sheet.name] ?? {};
  const editedMap = useMemo(() => new Map(Object.entries(sheetEdits)), [sheetEdits]);
  const nEdits = Object.values(edits).reduce((n, m) => n + Object.keys(m).length, 0) + ops.length;

  useEffect(() => {
    if (!sel) return;
    const k = key(sel.r, sel.c);
    setText(sheetEdits[k] ?? rawInput(sheet.cells[k]));
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sel?.r, sel?.c, si]);

  const commit = (move = true) => {
    if (!sel) return;
    const k = key(sel.r, sel.c);
    const original = rawInput(sheet.cells[k]);
    setEdits((e) => {
      const m = { ...(e[sheet.name] ?? {}) };
      if (text === original) delete m[k]; else m[k] = text;
      return { ...e, [sheet.name]: m };
    });
    if (move) setSel({ r: sel.r + 1, c: sel.c, side: 'new' });
  };

  const shiftRows = (r: number, delta: 1 | -1) => {
    setSheets((all) => all.map((s, i) => {
      if (i !== si) return s;
      const cells: Record<string, CellModel> = {};
      for (const c of Object.values(s.cells)) {
        if (delta === -1 && c.r === r) continue;
        const nr = c.r >= r + (delta === -1 ? 1 : 0) ? c.r + delta : c.r;
        cells[key(nr, c.c)] = { ...c, r: nr };
      }
      return { ...s, cells, rowCount: s.rowCount + delta };
    }));
    setEdits((e) => {
      const m: Record<string, string> = {};
      for (const [k, v] of Object.entries(e[sheet.name] ?? {})) {
        const [rr, cc] = k.split(':').map(Number);
        if (delta === -1 && rr === r) continue;
        const nr = rr >= r + (delta === -1 ? 1 : 0) ? rr + delta : rr;
        m[key(nr, cc)] = v;
      }
      return { ...e, [sheet.name]: m };
    });
    setOps((o) => [...o, { kind: delta === 1 ? 'insertRow' : 'deleteRow', sheet: sheet.name, row: r }]);
  };

  const save = async () => {
    setBusy(true);
    const payload: any[] = [...ops];
    for (const [sh, m] of Object.entries(edits)) for (const [k, input] of Object.entries(m)) {
      const [r, c] = k.split(':').map(Number);
      payload.push({ kind: 'set', sheet: sh, addr: a1(r, c), input });
    }
    try {
      await api(`/drafts/${draft.draft.id}/edits`, { body: { edits: payload, message } });
      toast('ok', 'Saved as a new draft version');
      nav(`/d/${draft.draft.id}`);
    } catch (e) { toast('error', (e as Error).message); setBusy(false); }
  };

  return (
    <div className="page wide">
      <div className="ph" style={{ marginBottom: 12 }}>
        <div className="grow">
          <h1>Edit in browser</h1>
          <div className="sub"><Link to={`/d/${draft.draft.id}`}><ArrowLeft size={13} /> {draft.draft.name}</Link> · editing {draft.head.draft_id ? `draft version ${draft.head.number}` : `Main version ${draft.head.number} (no draft versions yet)`} of {draft.file.name}</div>
        </div>
        <div className="actions" style={{ alignItems: 'center' }}>
          <input className="input" style={{ width: 320 }} placeholder="Describe your change (optional)" value={message} onChange={(e) => setMessage(e.target.value)} data-testid="edit-message" />
          <button className="btn" disabled={!nEdits} onClick={() => { setEdits({}); setOps([]); setSheets(model.sheets.map((s) => ({ ...s, cells: { ...s.cells } }))); }}><Undo2 size={15} /> Discard</button>
          <button className="btn primary" disabled={!nEdits || busy} onClick={save} data-testid="save-edits"><Save size={15} /> {busy ? 'Saving…' : `Save ${nEdits ? plural(nEdits, 'change') : ''} as new version`}</button>
        </div>
      </div>
      <div className="banner info small mb"><Info size={15} /> Type a number, text, a date (2027-01-31) or a formula starting with =. Formulas are recalculated when you save. Inserting a row shifts references below it exactly as Excel does.</div>
      <div className="diff-layout no-side" style={{ gridTemplateColumns: '1fr', height: 'calc(100vh - 250px)' }}>
        <div className="pane">
          <div className="formula-bar">
            <span className="addr">{sel ? a1(sel.r, sel.c) : '—'}</span>
            <input
              ref={inputRef} className="input" disabled={!sel} value={text} onChange={(e) => setText(e.target.value)}
              onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); commit(); } if (e.key === 'Escape' && sel) setText(sheetEdits[key(sel.r, sel.c)] ?? rawInput(sheet.cells[key(sel.r, sel.c)])); }}
              placeholder={sel ? 'Value or =formula, then Enter' : 'Select a cell'} data-testid="formula-input"
            />
            <button className="btn sm" disabled={!sel} onClick={() => commit(false)} data-testid="apply-cell">Apply</button>
            <span style={{ width: 1, height: 24, background: 'var(--border)' }} />
            <button className="btn sm" disabled={!sel} onClick={() => sel && shiftRows(sel.r, 1)} title="Insert a row above the selected cell" data-testid="insert-row"><Rows3 size={13} /> Insert row</button>
            <button className="btn sm" disabled={!sel} onClick={() => sel && shiftRows(sel.r, -1)} title="Delete the selected row"><Trash2 size={13} /> Delete row</button>
          </div>
          <Grid
            rows={plainAxis(sheet.rowCount, 5)} cols={plainAxis(sheet.colCount, 2)} before={sheet} after={sheet}
            selected={sel} onSelect={(s) => { setSel(s); setTimeout(() => inputRef.current?.focus(), 0); }} edited={editedMap} testId="editor-grid"
          />
          <div className="sheet-tabs">
            {sheets.map((s, i) => {
              const n = Object.keys(edits[s.name] ?? {}).length + ops.filter((o) => o.sheet === s.name).length;
              return <button key={s.name} className={`sheet-tab ${i === si ? 'active' : ''}`} onClick={() => { setSi(i); setSel(null); }}>{s.name}{n > 0 && <span className="dot">{n}</span>}</button>;
            })}
          </div>
        </div>
      </div>
    </div>
  );
}

function DocEditor({ draft, model }: { draft: any; model: DocModel }) {
  const nav = useNavigate();
  const toast = useToast();
  const [sel, setSel] = useState<number | null>(null);
  const [edits, setEdits] = useState<Map<number, string>>(new Map());
  const [message, setMessage] = useState('');
  const [busy, setBusy] = useState(false);
  const current = sel !== null ? edits.get(sel) ?? model.blocks[sel].text : '';
  const save = async () => {
    setBusy(true);
    try {
      await api(`/drafts/${draft.draft.id}/doc-edits`, { body: { blocks: [...edits.entries()].map(([index, text]) => ({ index, text })), message } });
      toast('ok', 'Saved as a new draft version');
      nav(`/d/${draft.draft.id}`);
    } catch (e) { toast('error', (e as Error).message); setBusy(false); }
  };
  return (
    <div className="page wide">
      <div className="ph" style={{ marginBottom: 12 }}>
        <div className="grow">
          <h1>Edit in browser</h1>
          <div className="sub"><Link to={`/d/${draft.draft.id}`}><ArrowLeft size={13} /> {draft.draft.name}</Link> · {draft.file.name}</div>
        </div>
        <div className="actions" style={{ alignItems: 'center' }}>
          <input className="input" style={{ width: 320 }} placeholder="Describe your change (optional)" value={message} onChange={(e) => setMessage(e.target.value)} />
          <button className="btn primary" disabled={!edits.size || busy} onClick={save} data-testid="save-doc-edits"><Save size={15} /> Save {edits.size ? plural(edits.size, 'paragraph') : ''} as new version</button>
        </div>
      </div>
      <div className="doc-layout" style={{ height: 'calc(100vh - 200px)' }}>
        <div className="pane"><DocView model={model} onSelect={setSel} selected={sel} edited={edits} /></div>
        <div className="pane">
          <div className="pane-h">Paragraph {sel !== null ? sel + 1 : ''}</div>
          <div className="pane-b inspector">
            {sel === null ? <div className="small muted">Click a paragraph to edit its wording. Formatting and numbering are kept.</div> : (
              <>
                <textarea className="textarea" style={{ minHeight: 260, fontFamily: 'Georgia, serif', fontSize: 14 }} value={current}
                  onChange={(e) => setEdits((m) => { const n = new Map(m); if (e.target.value === model.blocks[sel].text) n.delete(sel); else n.set(sel, e.target.value); return n; })} data-testid="para-editor" />
                {edits.has(sel) && <button className="btn sm" onClick={() => setEdits((m) => { const n = new Map(m); n.delete(sel); return n; })}><Undo2 size={13} /> Undo changes to this paragraph</button>}
              </>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
