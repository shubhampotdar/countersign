import { useState } from 'react';
import { Link, useNavigate, useParams } from 'react-router-dom';
import { Download, Eye, GitBranch, GitCompare, GitMerge, Tag, History, Activity, FileSearch, Gauge, Trash2, Lock, FileInput } from 'lucide-react';
import { T } from '../../shared/glossary';
import { api, downloadUrl, useApi } from '../api';
import { useCrumbs } from '../App';
import { ErrorBox, FileIcon, Loading, Modal, Person, StatusPill, Time, useToast } from '../components/ui';
import { VersionPreview } from '../components/VersionPreview';
import { PlaceCopyModal } from '../components/PlaceCopy';
import { EventLine } from '../components/Timeline';

export function FilePage() {
  const { id } = useParams();
  const { data, error, reload } = useApi<any>(`/files/${id}`);
  const [tab, setTab] = useState<'preview' | 'history' | 'drafts' | 'activity' | 'outputs'>('preview');
  const toast = useToast();
  const makeOutput = async (o: { sheet: string; r: number; c: number; label: string }) => {
    try { await api(`/files/${id}/key-outputs`, { body: o }); toast('ok', `“${o.label}” is now a key output`); reload(); }
    catch (e) { toast('error', (e as Error).message); throw e; }
  };
  const removeOutput = async (oid: number) => {
    try { await api(`/key-outputs/${oid}`, { method: 'DELETE' }); reload(); } catch (e) { toast('error', (e as Error).message); }
  };
  const [starting, setStarting] = useState(false);
  const [tagging, setTagging] = useState<any>(null);
  const [placing, setPlacing] = useState(false);
  useCrumbs(data ? [{ label: data.workspace.name, to: `/w/${data.workspace.id}` }, { label: data.file.name }] : null);
  if (error) return <div className="page"><ErrorBox error={error} /></div>;
  if (!data) return <div className="page"><Loading /></div>;
  const f = data.file;
  const activeDrafts = data.drafts.filter((d: any) => d.status === 'active');
  return (
    <div className="page">
      <div className="ph">
        <FileIcon kind={f.kind} />
        <div className="grow">
          <h1>{f.name}</h1>
          <div className="sub">
            <span className="tag main">{T.main} · version {data.main.number}</span>
            {data.main.tag && (data.main.locked ? <span className="lock-tag"><Lock size={10} /> {data.main.tag}</span> : <span className="tag release"><Tag size={10} /> {data.main.tag}</span>)}
            <span>updated <Time iso={data.main.created_at} /> by <Person id={data.main.author_id} withAvatar={false} /></span>
          </div>
        </div>
        <div className="actions">
          <a className="btn" href={downloadUrl(data.main.id)}><Download size={15} /> Download</a>
          <button className="btn" onClick={() => setPlacing(true)} data-testid="place-copy"><FileInput size={15} /> Upload a returned copy</button>
          <button className="btn primary" onClick={() => setStarting(true)} data-testid="start-draft"><GitBranch size={15} /> {T.startDraft}</button>
        </div>
      </div>
      <div className="banner info small mb">
        <GitBranch size={16} />
        <div>{T.main} is the agreed version and is protected. To change it, start a draft, make your edits, and ask for review. Approved changes are merged into {T.main}.</div>
      </div>
      {data.versions.some((v: any) => v.locked && v.id !== data.main.id) && (
        <div className="card mb" data-testid="locked-versions">
          <div className="list">
            {data.versions.filter((v: any) => v.locked && v.id !== data.main.id).map((v: any) => (
              <div key={v.id} className="list-item">
                <span className="lock-tag"><Lock size={11} /> {v.tag}</span>
                <span className="small muted grow">{T.main} version {v.number} · locked <Time iso={v.locked_at} /> by <Person id={v.locked_by} withAvatar={false} /></span>
                <Link className="btn sm primary" to={`/f/${f.id}/since/${v.id}`} data-testid={`since-${v.id}`}><GitCompare size={13} /> What changed since {v.tag}</Link>
              </div>
            ))}
          </div>
        </div>
      )}
      <div className="tabs">
        <button className={`tab ${tab === 'preview' ? 'active' : ''}`} onClick={() => setTab('preview')}><FileSearch size={15} /> {T.main}</button>
        <button className={`tab ${tab === 'history' ? 'active' : ''}`} onClick={() => setTab('history')} data-testid="tab-history"><History size={15} /> Version history <span className="count">{data.versions.length}</span></button>
        <button className={`tab ${tab === 'drafts' ? 'active' : ''}`} onClick={() => setTab('drafts')}><GitBranch size={15} /> {T.drafts} <span className="count">{activeDrafts.length}</span></button>
        {f.kind === 'xlsx' && <button className={`tab ${tab === 'outputs' ? 'active' : ''}`} onClick={() => setTab('outputs')} data-testid="tab-outputs"><Gauge size={15} /> Key outputs <span className="count">{data.keyOutputs.length}</span></button>}
        <button className={`tab ${tab === 'activity' ? 'active' : ''}`} onClick={() => setTab('activity')}><Activity size={15} /> Activity</button>
      </div>
      {tab === 'preview' && <VersionPreview versionId={data.main.id} fileId={f.id} blame onMakeOutput={f.kind === 'xlsx' ? makeOutput : undefined} outputs={data.keyOutputs} />}
      {tab === 'outputs' && (
        <div className="card" data-testid="outputs-card">
          <div className="card-h"><Gauge size={16} /><h3 className="grow">Key outputs</h3><span className="small muted">Values on {T.main} version {data.main.number}</span></div>
          <div className="card-b small muted" style={{ paddingBottom: 0 }}>The numbers reviewers care about. Every draft and change request shows how they move, and the workspace’s sign-off rule watches them. To add one, select a cell on the {T.main} tab and choose <b>Make this a key output</b>. They follow their cell when rows are inserted or deleted.</div>
          <table className="impact-table" style={{ marginTop: 12 }}>
            <thead><tr><th>Label</th><th>Cell</th><th className="num">Value now</th><th /></tr></thead>
            <tbody>
              {data.keyOutputs.length === 0 && <tr><td colSpan={4} className="muted">No key outputs yet.</td></tr>}
              {data.keyOutputs.map((o: any) => (
                <tr key={o.id} data-testid="output-row">
                  <td className="bold">{o.label}</td>
                  <td className="mono">{o.reading ? `${o.reading.sheet}!${o.reading.addr}` : <span className="warn-text">cell no longer found</span>}</td>
                  <td className="num bold">{o.reading?.text ?? '—'}</td>
                  <td className="num"><button className="btn sm ghost" title="Remove" onClick={() => removeOutput(o.id)}><Trash2 size={13} /></button></td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      {tab === 'history' && (
        <div className="card">
          <div className="list">
            {data.versions.map((v: any, i: number) => {
              const prev = data.versions[i + 1];
              return (
                <div key={v.id} className="list-item" data-testid="version-row">
                  <span className={`tl-icon ${v.source === 'merge' ? 'merged' : 'brand'}`} style={{ border: 0 }}>{v.source === 'merge' ? <GitMerge size={15} /> : <History size={15} />}</span>
                  <div className="grow" style={{ minWidth: 0 }}>
                    <div className="row" style={{ gap: 8 }}>
                      <b>Version {v.number}</b>
                      {i === 0 && <span className="tag main">current</span>}
                      {v.tag && (v.locked ? <span className="lock-tag"><Lock size={10} /> {v.tag}</span> : <span className="tag release"><Tag size={10} /> {v.tag}</span>)}
                    </div>
                    <div className="small mt-sm">{v.cr ? <>From <Link to={`/cr/${v.cr.id}`}>#{v.cr.number} {v.cr.title}</Link> (by <Person id={v.cr.author_id} withAvatar={false} />)</> : v.message}</div>
                    <div className="small muted mt-sm">{v.source === 'merge' ? 'Merged' : 'Added'} by <Person id={v.author_id} withAvatar={false} /> · <Time iso={v.created_at} /></div>
                  </div>
                  <div className="row" style={{ gap: 6 }}>
                    {prev && <Link className="btn sm" to={`/v/${v.id}?compare=${prev.id}`}><GitCompare size={13} /> What changed</Link>}
                    <Link className="btn sm" to={`/v/${v.id}`}><Eye size={13} /> View</Link>
                    <a className="btn sm" href={downloadUrl(v.id)}><Download size={13} /></a>
                    {v.locked
                      ? (i > 0 && <Link className="btn sm" to={`/f/${f.id}/since/${v.id}`}>Since then</Link>)
                      : <button className="btn sm ghost" onClick={() => setTagging(v)} title="Name and lock this version" data-testid={`lock-${v.number}`}><Lock size={13} /></button>}
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}
      {tab === 'drafts' && (
        <div className="card">
          <div className="list">
            {data.drafts.length === 0 && <div className="empty">No drafts yet.</div>}
            {data.drafts.map((d: any) => (
              <div key={d.id} className="list-item">
                <GitBranch size={18} color="var(--muted)" />
                <div className="grow">
                  <Link to={`/d/${d.id}`} className="bold">{d.name}</Link>
                  <div className="small muted mt-sm">started by <Person id={d.created_by} withAvatar={false} /> <Time iso={d.created_at} /> from {T.main} version {d.base.number} · {d.versions} draft version{d.versions === 1 ? '' : 's'}</div>
                </div>
                {d.cr ? <Link to={`/cr/${d.cr.id}`} className="row small" style={{ gap: 6 }}><StatusPill status={d.cr.status} /> #{d.cr.number}</Link>
                  : <span className="tag">{d.status === 'active' ? 'not in review yet' : d.status}</span>}
              </div>
            ))}
          </div>
        </div>
      )}
      {tab === 'activity' && <div className="card"><div className="card-b">{data.activity.map((e: any) => <EventLine key={e.id} e={e} showContext />)}</div></div>}
      {starting && <StartDraftModal fileId={f.id} mainNumber={data.main.number} onClose={() => setStarting(false)} />}
      {placing && <PlaceCopyModal fileId={f.id} kind={f.kind} onClose={() => setPlacing(false)} />}
      {tagging && <TagModal v={tagging} onClose={() => setTagging(null)} onDone={() => { setTagging(null); reload(); }} />}
    </div>
  );
}

function StartDraftModal({ fileId, mainNumber, onClose }: { fileId: number; mainNumber: number; onClose: () => void }) {
  const nav = useNavigate();
  const toast = useToast();
  const [name, setName] = useState('');
  const go = async () => {
    try { const d = await api(`/files/${fileId}/drafts`, { body: { name } }); nav(`/d/${d.id}`); }
    catch (e) { toast('error', (e as Error).message); }
  };
  return (
    <Modal title={T.startDraft} onClose={onClose} footer={<><button className="btn" onClick={onClose}>Cancel</button><button className="btn primary" disabled={!name.trim()} onClick={go} data-testid="create-draft">Start draft</button></>}>
      <label className="field">What are you working on?
        <input className="input" autoFocus value={name} onChange={(e) => setName(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && name.trim() && go()} placeholder="e.g. 2027 opex budget" data-testid="draft-name" />
        <span className="hint">Your draft starts as a copy of {T.main} version {mainNumber}. {T.main} is not affected until your changes are approved and merged.</span>
      </label>
    </Modal>
  );
}

function TagModal({ v, onClose, onDone }: { v: any; onClose: () => void; onDone: () => void }) {
  const toast = useToast();
  const [name, setName] = useState('');
  const save = async () => {
    try { await api(`/versions/${v.id}/lock`, { body: { name } }); onDone(); toast('ok', `Version ${v.number} locked as “${name}”`); }
    catch (e) { toast('error', (e as Error).message); }
  };
  return (
    <Modal title={`Name and lock version ${v.number}`} onClose={onClose} footer={<><button className="btn" onClick={onClose}>Cancel</button><button className="btn primary" disabled={!name.trim()} onClick={save} data-testid="lock-save"><Lock size={14} /> Lock</button></>}>
      <label className="field">Name<input className="input" autoFocus value={name} onChange={(e) => setName(e.target.value)} placeholder="e.g. IC version, Sent to lender 12 Nov, Execution version" data-testid="lock-name" />
        <span className="hint">A locked version keeps this name for good and appears at the top of the file page, one click away from “what changed since”.</span>
      </label>
    </Modal>
  );
}
