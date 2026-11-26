import { useEffect, useState } from 'react';
import { Gauge, History } from 'lucide-react';
import { T } from '../../shared/glossary';
import { api, useApi } from '../api';
import { Grid, a1, key, plainAxis, type Selection } from './SheetGrid';
import { DocView } from './DocDiff';
import { BlameLine } from './XlsxDiff';
import { ErrorBox, Loading, Person, Time } from './ui';

/** Read-only view of one version, with "last changed by" for versions on Main. */
export function VersionPreview({ versionId, fileId, blame, onMakeOutput, outputs }: {
  versionId: number; fileId: number; blame: boolean;
  /** offer "make this a key output" for the selected cell */
  onMakeOutput?: (o: { sheet: string; r: number; c: number; label: string }) => Promise<void>;
  outputs?: { label: string; reading: { sheet: string; addr: string } | null }[];
}) {
  const { data, error } = useApi<any>(`/versions/${versionId}/view`, [versionId]);
  const [si, setSi] = useState(0);
  const [sel, setSel] = useState<Selection | null>(null);
  const [block, setBlock] = useState<number | null>(null);
  useEffect(() => { setSel(null); setBlock(null); }, [versionId]);
  if (error) return <ErrorBox error={error} />;
  if (!data) return <Loading />;
  if (data.kind === 'docx') {
    return (
      <div className="doc-layout" style={{ height: 'calc(100vh - 250px)' }}>
        <div className="pane"><DocView model={data.model} onSelect={setBlock} selected={block} /></div>
        <div className="pane">
          <div className="pane-h">Paragraph</div>
          <div className="pane-b inspector">
            {block === null ? <div className="small muted">Click a paragraph to see who last changed it.</div> : (
              <>
                <div className="bold">Paragraph {block + 1}</div>
                <div className="valbox" style={{ fontFamily: 'Georgia, serif' }}>{data.model.blocks[block].text}</div>
                {blame && <DocBlame fileId={fileId} block={block} />}
              </>
            )}
          </div>
        </div>
      </div>
    );
  }
  const sheet = data.model.sheets[si];
  const cell = sel ? sheet.cells[key(sel.r, sel.c)] : undefined;
  return (
    <div className="diff-layout no-side" style={{ height: 'calc(100vh - 250px)' }}>
      <div className="pane">
        <Grid rows={plainAxis(sheet.rowCount, 3)} cols={plainAxis(sheet.colCount, 1)} before={sheet} after={sheet} selected={sel} onSelect={setSel} testId="preview-grid" />
        <div className="sheet-tabs">
          {data.model.sheets.map((s: any, i: number) => (
            <button key={s.name} className={`sheet-tab ${i === si ? 'active' : ''}`} onClick={() => { setSi(i); setSel(null); }}>{s.name}</button>
          ))}
        </div>
      </div>
      <div className="pane">
        <div className="pane-h">Cell</div>
        <div className="pane-b inspector">
          {!sel ? <div className="small muted">Click a cell to see its formula{blame ? ' and who last changed it' : ''}.</div> : (
            <>
              <div className="bold" style={{ fontSize: 15 }}>{sheet.name}!{a1(sel.r, sel.c)}</div>
              <div className="valbox"><div className="v">{cell?.text || '(empty)'}</div>{cell?.formula && <div className="f">={cell.formula}</div>}</div>
              {(() => {
                const existing = outputs?.find((o) => o.reading?.sheet === sheet.name && o.reading?.addr === a1(sel.r, sel.c));
                if (existing) return <div className="tag ok" style={{ alignSelf: 'flex-start' }}>Key output: {existing.label}</div>;
                return onMakeOutput && cell ? <MakeOutput key={`${sheet.name}!${sel.r}:${sel.c}`} suggested={rowLabelOf(sheet, sel.r)} onSave={(label) => onMakeOutput({ sheet: sheet.name, r: sel.r, c: sel.c, label })} /> : null;
              })()}
              {blame && cell && <BlameLine fileId={fileId} sheet={sheet.name} r={sel.r} c={sel.c} />}
            </>
          )}
        </div>
      </div>
    </div>
  );
}

function rowLabelOf(sheet: any, r: number): string {
  for (let c = 1; c <= sheet.colCount; c++) {
    const x = sheet.cells[key(r, c)];
    if (x && !x.formula && typeof x.value === 'string' && x.value.trim()) return x.value.trim();
  }
  return '';
}

function MakeOutput({ suggested, onSave }: { suggested: string; onSave: (label: string) => Promise<void> }) {
  const [open, setOpen] = useState(false);
  const [label, setLabel] = useState(suggested);
  const [busy, setBusy] = useState(false);
  if (!open) return <button className="btn sm" style={{ alignSelf: 'flex-start' }} onClick={() => setOpen(true)} data-testid="make-output"><Gauge size={13} /> Make this a key output</button>;
  return (
    <div className="valbox col" style={{ gap: 8 }}>
      <label className="field">Label<input className="input" autoFocus value={label} onChange={(e) => setLabel(e.target.value)} data-testid="output-label" /></label>
      <div className="small muted">Key outputs are shown before and after on every draft and change request, and can trigger sign-off rules.</div>
      <div className="row"><span className="grow" /><button className="btn sm" onClick={() => setOpen(false)}>Cancel</button><button className="btn sm primary" disabled={!label.trim() || busy} onClick={async () => { setBusy(true); try { await onSave(label); setOpen(false); } finally { setBusy(false); } }} data-testid="save-output">Add key output</button></div>
    </div>
  );
}

function DocBlame({ fileId, block }: { fileId: number; block: number }) {
  const [b, setB] = useState<any>(undefined);
  useEffect(() => { setB(undefined); api(`/files/${fileId}/blame?block=${block}`).then(setB).catch(() => setB(null)); }, [fileId, block]);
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
