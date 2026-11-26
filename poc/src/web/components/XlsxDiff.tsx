import { useEffect, useMemo, useState } from 'react';
import { ArrowRight, ChevronDown, ChevronRight, Eye, EyeOff, History, MessageSquare, Minus, Plus } from 'lucide-react';
import type { WorkbookModel } from '../../engine/xlsx/types';
import type { CellChange, SheetDiff, WorkbookDiff } from '../../engine/xlsx/diff';
import { T } from '../../shared/glossary';
import { api } from '../api';
import { Grid, a1, colLetters, key, type Selection } from './SheetGrid';
import { NewComment, ThreadCard, type Thread } from './Comments';
import { Person, Time, plural } from './ui';

const TYPE_LABEL: Record<string, string> = { input: T.input, formula: T.formula, recalc: T.recalc, format: T.format };

export function TypeBadge({ type, hardcoded }: { type: string; hardcoded?: boolean }) {
  return <span className={`type-badge ${type}`}>{hardcoded ? 'Formula replaced by a typed value' : TYPE_LABEL[type] ?? type}</span>;
}

interface Props {
  diff: WorkbookDiff;
  before: WorkbookModel;
  after: WorkbookModel;
  threads?: Thread[];
  crId?: number;
  canComment?: boolean;
  onThreadsChanged?: () => void;
  fileId?: number;
  initialFocus?: { sheet: string; r: number; c: number } | null;
}

export function XlsxDiffView({ diff, before, after, threads = [], crId, canComment, onThreadsChanged, initialFocus }: Props) {
  const sheets = diff.sheets;
  const firstChanged = Math.max(0, sheets.findIndex((s) => s.status !== 'unchanged'));
  const [si, setSi] = useState(firstChanged);
  const [sel, setSel] = useState<Selection | null>(null);
  const [scrollToken, setScrollToken] = useState(0);
  const [showRecalc, setShowRecalc] = useState(true);
  const [openRecalc, setOpenRecalc] = useState<Record<number, boolean>>({});
  const sd = sheets[si];
  const beforeSheet = sd?.oldName ? before.sheets.find((s) => s.name === sd.oldName) : undefined;
  const afterSheet = sd?.newName ? after.sheets.find((s) => s.name === sd.newName) : undefined;

  const changeMap = useMemo(() => new Map((sd?.changes ?? []).map((c) => [key(c.newR, c.newC), c])), [sd]);
  const sheetThreads = threads.filter((t) => t.anchor?.sheet && t.anchor.sheet === sd?.newName && !t.outdated);
  const marks = useMemo(() => new Set(sheetThreads.map((t) => key(t.anchor!.r!, t.anchor!.c!))), [sheetThreads]);

  const jump = (sheetIndex: number, s: Selection) => {
    setSi(sheetIndex);
    setSel(s);
    setScrollToken((n) => n + 1);
  };

  useEffect(() => {
    if (!initialFocus) return;
    const idx = sheets.findIndex((s) => s.newName === initialFocus.sheet);
    if (idx >= 0) jump(idx, { r: initialFocus.r, c: initialFocus.c, side: 'new' });
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [initialFocus?.sheet, initialFocus?.r, initialFocus?.c]);

  if (!sd) return <div className="empty">This workbook has no sheets.</div>;
  const rows = sd.rows.length ? sd.rows : [];
  const cols = sd.cols.length ? sd.cols : [];
  const counts = diff.counts;

  return (
    <div className="col" style={{ gap: 10 }}>
      <div className="row" style={{ flexWrap: 'wrap', gap: 14 }}>
        <div className="legend">
          <span><i className="swatch input" /> {T.input} <b>{counts.input}</b></span>
          <span><i className="swatch formula" /> {T.formula} <b>{counts.formula}</b></span>
          <span><i className="swatch recalc" /> {T.recalc} <b>{counts.recalc}</b></span>
          {counts.format > 0 && <span><i className="swatch format" /> {T.format} <b>{counts.format}</b></span>}
          <span><i className="swatch ins" /> Inserted <b>{counts.rowsInserted + counts.colsInserted}</b></span>
          <span><i className="swatch del" /> Deleted <b>{counts.rowsDeleted + counts.colsDeleted}</b></span>
        </div>
        <span className="grow" />
        <label className="toggle" title="Recalculated cells only changed because something they depend on changed">
          <input type="checkbox" checked={showRecalc} onChange={(e) => setShowRecalc(e.target.checked)} />
          {showRecalc ? <Eye size={14} /> : <EyeOff size={14} />} Highlight recalculated cells
        </label>
      </div>
      <div className="diff-layout">
        <div className="pane">
          <div className="pane-h">Changes</div>
          <div className="pane-b" data-testid="change-list">
            {sheets.map((s, idx) => (
              <ChangeGroup
                key={idx} s={s} idx={idx} active={sel} activeSheet={si}
                openRecalc={!!openRecalc[idx]} toggleRecalc={() => setOpenRecalc((o) => ({ ...o, [idx]: !o[idx] }))}
                onJump={jump}
              />
            ))}
          </div>
        </div>
        <div className="pane">
          <div className="pane-h">
            <span className="ellipsis">{sd.newName ?? sd.oldName}</span>
            {sd.status === 'renamed' && <span className="tag">renamed from “{sd.oldName}”</span>}
            {sd.status === 'added' && <span className="tag ok">new sheet</span>}
            {sd.status === 'removed' && <span className="tag bad">sheet removed</span>}
            <span className="grow" />
            {sel && <span className="mono muted">{sel.side === 'old' ? 'was ' : ''}{a1(sel.r, sel.c)}</span>}
          </div>
          <Grid
            rows={rows} cols={cols} before={beforeSheet} after={afterSheet}
            changes={changeMap} selected={sel} onSelect={(s) => setSel(s)} marks={marks}
            hideRecalc={!showRecalc} scrollToken={scrollToken} testId="diff-grid"
          />
          <div className="sheet-tabs">
            {sheets.map((s, idx) => {
              const n = s.counts.input + s.counts.formula + s.counts.format + s.counts.rowsInserted + s.counts.rowsDeleted + s.counts.colsInserted + s.counts.colsDeleted;
              return (
                <button key={idx} className={`sheet-tab ${idx === si ? 'active' : ''}`} onClick={() => { setSi(idx); setSel(null); }} data-testid={`sheet-tab-${s.newName ?? s.oldName}`}>
                  {s.status === 'added' && <Plus size={12} color="#1b6b33" />}
                  {s.status === 'removed' && <Minus size={12} color="#8a241c" />}
                  <span style={s.status === 'removed' ? { textDecoration: 'line-through' } : undefined}>{s.newName ?? s.oldName}</span>
                  {n > 0 ? <span className="dot">{n}</span> : s.counts.recalc > 0 ? <span className="dot quiet" title="Recalculated only">{s.counts.recalc}</span> : null}
                </button>
              );
            })}
          </div>
        </div>
        <div className="pane">
          <div className="pane-h">Cell details</div>
          <div className="pane-b">
            <Inspector
              sd={sd} sel={sel} beforeSheet={beforeSheet} afterSheet={afterSheet} change={sel?.side === 'new' ? changeMap.get(key(sel.r, sel.c)) : undefined}
              threads={sheetThreads.filter((t) => sel && sel.side === 'new' && t.anchor!.r === sel.r && t.anchor!.c === sel.c)}
              crId={crId} canComment={canComment} onThreadsChanged={onThreadsChanged}
            />
          </div>
        </div>
      </div>
    </div>
  );
}

function ChangeGroup({ s, idx, active, activeSheet, openRecalc, toggleRecalc, onJump }: {
  s: SheetDiff; idx: number; active: Selection | null; activeSheet: number; openRecalc: boolean; toggleRecalc: () => void;
  onJump: (i: number, s: Selection) => void;
}) {
  const main = s.changes.filter((c) => c.type !== 'recalc');
  const recalc = s.changes.filter((c) => c.type === 'recalc');
  if (s.status === 'unchanged') return null;
  const isActive = (r: number, c: number) => activeSheet === idx && active?.side === 'new' && active.r === r && active.c === c;
  return (
    <div className="chg-group">
      <div className="chg-group-h"><span>{s.newName ?? s.oldName}</span><span>{s.status !== 'modified' ? s.status : ''}</span></div>
      {s.structural.map((st, i) => {
        const ins = st.kind.endsWith('inserted');
        const isRow = st.kind.startsWith('row');
        const where = isRow ? `Row ${st.index}` : `Column ${colLetters(st.index)}`;
        return (
          <div key={`s${i}`} className="chg" onClick={() => onJump(idx, isRow ? { r: st.index, c: 1, side: ins ? 'new' : 'old' } : { r: 1, c: st.index, side: ins ? 'new' : 'old' })}>
            <i className={`swatch ${ins ? 'ins' : 'del'} sw`} />
            <div className="grow">
              <div><b>{ins ? (isRow ? T.rowInserted : T.colInserted) : (isRow ? T.rowDeleted : T.colDeleted)}</b> <span className="addr">{where}</span></div>
              {st.label && <div className="vals ellipsis">{st.label}</div>}
            </div>
          </div>
        );
      })}
      {main.map((c, i) => (
        <ChangeItem key={i} c={c} active={isActive(c.newR, c.newC)} onClick={() => onJump(idx, { r: c.newR, c: c.newC, side: 'new' })} />
      ))}
      {recalc.length > 0 && (
        <>
          <div className="chg muted" onClick={toggleRecalc} data-testid="recalc-toggle">
            {openRecalc ? <ChevronDown size={14} /> : <ChevronRight size={14} />}
            <span><i className="swatch recalc" style={{ verticalAlign: -1 }} /> {plural(recalc.length, 'recalculated cell')} <span className="tiny">(downstream effect)</span></span>
          </div>
          {openRecalc && recalc.map((c, i) => (
            <ChangeItem key={`r${i}`} c={c} active={isActive(c.newR, c.newC)} onClick={() => onJump(idx, { r: c.newR, c: c.newC, side: 'new' })} />
          ))}
        </>
      )}
    </div>
  );
}

function ChangeItem({ c, active, onClick }: { c: CellChange; active: boolean; onClick: () => void }) {
  return (
    <div className={`chg ${active ? 'active' : ''}`} onClick={onClick} data-testid="change-item">
      <i className={`swatch ${c.type} sw`} />
      <div className="grow" style={{ minWidth: 0 }}>
        <div className="row" style={{ gap: 6 }}><span className="ellipsis">{c.label ?? c.newAddr}</span><span className="addr">{c.newAddr}</span></div>
        <div className="vals ellipsis">
          {c.type === 'formula'
            ? <span title={`Before: ${c.before?.formula ? '=' + c.before.formula : c.before?.text || 'empty'}`}>{c.hardcoded ? <><span className="from">formula</span> <ArrowRight size={10} /> <span className="to">{c.after?.text}</span></> : <span className="to" style={{ fontFamily: 'var(--mono)', fontWeight: 500, fontSize: 11.5 }}>{c.after?.formula ? `=${c.after.formula}` : c.after?.text || 'empty'}</span>}</span>
            : <><span className="from">{c.before?.text || 'empty'}</span> <ArrowRight size={10} /> <span className="to">{c.after?.text || 'empty'}</span></>}
        </div>
      </div>
    </div>
  );
}

function Inspector({ sd, sel, beforeSheet, afterSheet, change, threads, crId, canComment, onThreadsChanged }: {
  sd: SheetDiff; sel: Selection | null; beforeSheet?: any; afterSheet?: any; change?: CellChange;
  threads: Thread[]; crId?: number; canComment?: boolean; onThreadsChanged?: () => void;
}) {
  if (!sel) {
    return (
      <div className="inspector">
        <div className="muted small">Click any cell to see what it was before and after, its formula, and comments. Use the list on the left to jump between changes.</div>
        <div className="col small" style={{ gap: 6 }}>
          <div><i className="swatch input" /> <b>{T.input}</b>: someone typed a different number or text.</div>
          <div><i className="swatch formula" /> <b>{T.formula}</b>: the calculation itself was edited.</div>
          <div><i className="swatch recalc" /> <b>{T.recalc}</b>: same formula, new result because an input changed.</div>
          <div><i className="swatch ins" /> <b>Inserted</b> / <i className="swatch del" /> <b>deleted</b> rows and columns. References that only shifted are not counted as changes.</div>
        </div>
      </div>
    );
  }
  const rowEntry = sel.side === 'new' ? sd.rows.find((e) => e.new === sel.r) : sd.rows.find((e) => e.old === sel.r && e.new === null);
  const colEntry = sel.side === 'new' ? sd.cols.find((e) => e.new === sel.c) : sd.cols.find((e) => e.old === sel.c);
  const oldR = rowEntry?.old ?? null, oldC = colEntry?.old ?? null;
  const beforeCell = oldR && oldC ? beforeSheet?.cells[key(oldR, oldC)] : undefined;
  const afterCell = sel.side === 'new' ? afterSheet?.cells[key(sel.r, sel.c)] : undefined;
  const structural = rowEntry?.status === 'inserted' ? 'ins' : rowEntry?.status === 'deleted' ? 'del' : colEntry?.status === 'inserted' ? 'ins' : colEntry?.status === 'deleted' ? 'del' : null;
  const anchor = sel.side === 'new' && sd.newName ? { sheet: sd.newName, r: sel.r, c: sel.c, addr: a1(sel.r, sel.c) } : null;
  return (
    <div className="inspector" data-testid="inspector">
      <div className="row">
        <div className="grow">
          <div className="bold" style={{ fontSize: 15 }}>{sd.newName ?? sd.oldName}!{a1(sel.r, sel.c)}</div>
          {change?.label && <div className="muted small">{change.label}</div>}
        </div>
        {change ? <TypeBadge type={change.type} hardcoded={change.hardcoded} />
          : structural ? <span className={`type-badge ${structural}`}>{structural === 'ins' ? 'Inserted' : 'Deleted'}</span>
            : <span className="type-badge none">Unchanged</span>}
      </div>
      {sel.side === 'new' && oldR && oldC && (oldR !== sel.r || oldC !== sel.c) && (
        <div className="small muted">Was {a1(oldR, oldC)} before rows or columns were inserted or deleted.</div>
      )}
      {(beforeCell || change?.before) && (structural !== 'ins') && (
        <div className="valbox before">
          <div className="tiny muted bold">BEFORE</div>
          <div className="v">{beforeCell?.text || '(empty)'}</div>
          {beforeCell?.formula && <div className="f">={beforeCell.formula}</div>}
        </div>
      )}
      {sel.side === 'new' && (
        <div className="valbox after">
          <div className="tiny muted bold">{structural === 'ins' ? 'NEW' : 'AFTER'}</div>
          <div className="v">{afterCell?.text || '(empty)'}</div>
          {afterCell?.formula && <div className="f">={afterCell.formula}</div>}
        </div>
      )}
      {change?.type === 'recalc' && <div className="small muted">The formula is unchanged; the result moved because a cell it depends on changed.</div>}
      {change?.hardcoded && <div className="banner warn small">A formula was overwritten with a typed number. This breaks the link to the inputs.</div>}
      {crId !== undefined && anchor && (
        <div className="col" style={{ gap: 10 }}>
          <div className="row small bold"><MessageSquare size={14} /> Comments on this cell</div>
          {threads.map((t) => <ThreadCard key={t.id} t={t} compact onChanged={() => onThreadsChanged?.()} canWrite={canComment} />)}
          {canComment && <NewComment crId={crId} anchor={anchor} onPosted={() => onThreadsChanged?.()} placeholder={`Comment on ${a1(sel.r, sel.c)}…`} />}
        </div>
      )}
    </div>
  );
}

/** "Last changed by" lookup for a cell on Main. */
export function BlameLine({ fileId, sheet, r, c }: { fileId: number; sheet: string; r: number; c: number }) {
  const [b, setB] = useState<any>(undefined);
  useEffect(() => {
    setB(undefined);
    api(`/files/${fileId}/blame?sheet=${encodeURIComponent(sheet)}&r=${r}&c=${c}`).then(setB).catch(() => setB(null));
  }, [fileId, sheet, r, c]);
  if (b === undefined) return <div className="small muted">Looking up history…</div>;
  if (!b) return null;
  return (
    <div className="valbox small" data-testid="blame">
      <div className="row" style={{ gap: 6 }}><History size={13} /> <span className="muted">{T.lastChangedBy}</span></div>
      <div className="mt-sm"><Person id={b.author.id} /> in {b.cr ? <a href={`/cr/${b.cr.id}`}>#{b.cr.number} {b.cr.title}</a> : <>version {b.version.number}</>}</div>
      <div className="muted tiny mt-sm">Main version {b.version.number} · <Time iso={b.version.created_at} /></div>
    </div>
  );
}
