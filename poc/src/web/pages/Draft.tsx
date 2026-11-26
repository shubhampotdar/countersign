import { useRef, useState } from 'react';
import { Link, useNavigate, useParams } from 'react-router-dom';
import { Download, GitBranch, GitCompare, GitPullRequest, PencilLine, Upload, Wand2, Info, Trash2 } from 'lucide-react';
import { T } from '../../shared/glossary';
import { api, downloadUrl, useApi } from '../api';
import { useCrumbs } from '../App';
import { Avatar, ErrorBox, FileIcon, Loading, Modal, Person, StatusPill, Time, fmtBytes, useSession, useToast } from '../components/ui';
import { ImpactPanel } from '../components/Impact';

export function DraftPage() {
  const { id } = useParams();
  const { data, error, reload } = useApi<any>(`/drafts/${id}`);
  const [asking, setAsking] = useState(false);
  const toast = useToast();
  const nav = useNavigate();
  const { users } = useSession();
  useCrumbs(data ? [
    { label: data.workspace.name, to: `/w/${data.workspace.id}` },
    { label: data.file.name, to: `/f/${data.file.id}` },
    { label: `${T.draft}: ${data.draft.name}` },
  ] : null);
  if (error) return <div className="page"><ErrorBox error={error} /></div>;
  if (!data) return <div className="page"><Loading /></div>;
  const d = data.draft, f = data.file;
  const active = d.status === 'active';
  const hasChanges = d.head_version_id !== d.base_version_id;
  const openCr = data.cr && data.cr.status === 'open' ? data.cr : null;
  const discard = async () => {
    if (!confirm('Discard this draft? Its versions stay in the history but it can no longer be merged.')) return;
    try { await api(`/drafts/${d.id}/close`, { body: {} }); toast('ok', 'Draft discarded'); nav(`/f/${f.id}`); } catch (e) { toast('error', (e as Error).message); }
  };
  return (
    <div className="page">
      <div className="ph">
        <FileIcon kind={f.kind} />
        <div className="grow">
          <div className="title-row"><h1>{d.name}</h1><span className="pill draft"><GitBranch size={13} /> {T.draft}{!active ? ` · ${d.status}` : ''}</span></div>
          <div className="sub">
            <span>Draft of <Link to={`/f/${f.id}`}>{f.name}</Link></span>·
            <span>started by <Person id={d.created_by} withAvatar={false} /> <Time iso={d.created_at} /> from {T.main} version {data.base.number}</span>
          </div>
        </div>
        <div className="actions">
          <a className="btn" href={downloadUrl(data.head.id)} data-testid="download-latest"><Download size={15} /> Download latest</a>
          {active && <Link className="btn" to={`/d/${d.id}/edit`} data-testid="edit-in-browser"><PencilLine size={15} /> Edit in browser</Link>}
          {active && !openCr && <button className="btn primary" disabled={!hasChanges} onClick={() => setAsking(true)} title={hasChanges ? '' : 'Add a version first'} data-testid="ask-review"><GitPullRequest size={15} /> {T.openChangeRequest}</button>}
          {openCr && <Link className="btn primary" to={`/cr/${openCr.id}`}><GitPullRequest size={15} /> View {T.changeRequest.toLowerCase()} #{openCr.number}</Link>}
        </div>
      </div>

      {data.cr && data.cr.status !== 'open' && (
        <div className="banner info mb"><Info size={16} /><div>This draft’s {T.changeRequest.toLowerCase()} <Link to={`/cr/${data.cr.id}`}>#{data.cr.number}</Link> is <b>{data.cr.status}</b>.</div></div>
      )}
      {active && data.mainMoved && (
        <div className="banner warn mb"><Info size={16} /><div>{T.main} has moved on since this draft started (now version {data.mainVersion.number}). That is fine: when this is merged, both sets of changes are combined, and anything that clashes is shown for a decision.</div></div>
      )}

      <div className="grid-2">
        <div className="col gap-lg">
          <ImpactPanel impact={data.impact} />
          <div className="card">
            <div className="card-h"><h3 className="grow">Changes in this draft</h3>{hasChanges && <Link className="btn sm" to={`/v/${data.head.id}?compare=${data.base.id}`}><GitCompare size={13} /> Compare with starting point</Link>}</div>
            <div className="card-b">
              {hasChanges ? <div className="bold" data-testid="draft-summary">{data.summary}</div> : <div className="muted">No changes yet. Upload an edited file or edit in the browser.</div>}
              <div className="small muted mt-sm">Compared with {T.main} version {data.base.number}, the {T.startingPoint} of this draft.</div>
            </div>
          </div>
          {active && <UploadCard draftId={d.id} kind={f.kind} onDone={reload} />}
        </div>
        <div className="col">
          <div className="card">
            <div className="card-h"><h3>{T.versions} in this draft</h3></div>
            <div className="list">
              {data.versions.length === 0 && <div className="empty small">None yet</div>}
              {data.versions.map((v: any) => (
                <div key={v.id} className="list-item" style={{ alignItems: 'flex-start' }}>
                  <Avatar user={users[v.author_id]} size="sm" />
                  <div className="grow" style={{ minWidth: 0 }}>
                    <div className="small"><b>Draft version {v.number}</b> <span className="muted">· {v.source === 'editor' ? 'edited in browser' : 'uploaded'}</span></div>
                    <div className="small mt-sm">{v.message}</div>
                    <div className="tiny muted mt-sm"><Time iso={v.created_at} /> · {fmtBytes(v.size)}</div>
                    {v.write_mode === 'rebuild' && <div className="tiny warn-text mt-sm">Saved by rebuilding the file: charts, pivot tables, images or macros may have been lost.</div>}
                  </div>
                  <a className="btn sm ghost" href={downloadUrl(v.id)} title="Download"><Download size={13} /></a>
                </div>
              ))}
              <div className="list-item small muted"><GitBranch size={14} /> Started from {T.main} version {data.base.number}</div>
            </div>
          </div>
          {active && !openCr && <button className="btn danger sm" onClick={discard}><Trash2 size={13} /> Discard draft</button>}
        </div>
      </div>
      {asking && <AskReviewModal draft={d} file={f} onClose={() => setAsking(false)} />}
    </div>
  );
}

function UploadCard({ draftId, kind, onDone }: { draftId: number; kind: 'xlsx' | 'docx'; onDone: () => void }) {
  const toast = useToast();
  const [file, setFile] = useState<File | null>(null);
  const [message, setMessage] = useState('');
  const [over, setOver] = useState(false);
  const [busy, setBusy] = useState(false);
  const input = useRef<HTMLInputElement>(null);
  const submit = async () => {
    if (!file) return;
    setBusy(true);
    const form = new FormData();
    form.append('file', file);
    form.append('message', message);
    try {
      await api(`/drafts/${draftId}/versions`, { form });
      toast('ok', 'New version added to the draft');
      setFile(null); setMessage('');
      onDone();
    } catch (e) { toast('error', (e as Error).message); } finally { setBusy(false); }
  };
  return (
    <div className="card">
      <div className="card-h"><Upload size={16} /><h3 className="grow">{T.addVersion}</h3></div>
      <div className="card-b col" style={{ gap: 12 }}>
        <div className="small muted">Download the latest version, edit it in {kind === 'xlsx' ? 'Excel' : 'Word'} as usual, then upload it here.</div>
        <div
          className={`dropzone ${over ? 'over' : ''}`}
          onClick={() => input.current?.click()}
          onDragOver={(e) => { e.preventDefault(); setOver(true); }}
          onDragLeave={() => setOver(false)}
          onDrop={(e) => { e.preventDefault(); setOver(false); setFile(e.dataTransfer.files?.[0] ?? null); }}
        >
          <Upload size={20} />
          <div className="mt-sm">{file ? <b>{file.name}</b> : <>Drop your edited {kind === 'xlsx' ? 'workbook (.xlsx)' : 'document (.docx)'} here, or click to choose</>}</div>
          <input ref={input} type="file" accept={kind === 'xlsx' ? '.xlsx' : '.docx'} hidden onChange={(e) => setFile(e.target.files?.[0] ?? null)} data-testid="upload-input" />
        </div>
        <label className="field">What did you change?
          <input className="input" value={message} onChange={(e) => setMessage(e.target.value)} placeholder="e.g. Updated opex to the 2027 budget" data-testid="upload-message" />
        </label>
        <div className="row">
          <a className="small row" style={{ gap: 5 }} href={`/api/drafts/${draftId}/sample-edit`} title="Demo helper: a copy of the latest version with a few realistic edits, as if edited in Office">
            <Wand2 size={13} /> Demo: download a sample edited copy
          </a>
          <span className="grow" />
          <button className="btn primary" disabled={!file || busy} onClick={submit} data-testid="upload-submit"><Upload size={15} /> {busy ? 'Uploading…' : 'Upload version'}</button>
        </div>
      </div>
    </div>
  );
}

function AskReviewModal({ draft, file, onClose }: { draft: any; file: any; onClose: () => void }) {
  const { boot, userId } = useSession();
  const nav = useNavigate();
  const toast = useToast();
  const [title, setTitle] = useState(draft.name);
  const [description, setDescription] = useState('');
  const others = (boot?.users ?? []).filter((u) => u.id !== userId);
  const [reviewers, setReviewers] = useState<string[]>(others.filter((u) => u.id === (file.kind === 'docx' ? 'david' : 'elena')).map((u) => u.id));
  const [busy, setBusy] = useState(false);
  const submit = async () => {
    setBusy(true);
    try {
      const cr = await api(`/drafts/${draft.id}/change-request`, { body: { title, description, reviewers } });
      toast('ok', `${T.changeRequest} #${cr.number} opened`);
      nav(`/cr/${cr.id}`);
    } catch (e) { toast('error', (e as Error).message); setBusy(false); }
  };
  return (
    <Modal title={T.openChangeRequest} onClose={onClose} width={600} footer={<><button className="btn" onClick={onClose}>Cancel</button><button className="btn primary" disabled={!title.trim() || busy} onClick={submit} data-testid="open-cr"><GitPullRequest size={15} /> Open {T.changeRequest.toLowerCase()}</button></>}>
      <label className="field">Title<input className="input" value={title} onChange={(e) => setTitle(e.target.value)} data-testid="cr-title" /></label>
      <label className="field">Description <span className="hint">Why are you making this change? What should reviewers look at?</span>
        <textarea className="textarea" value={description} onChange={(e) => setDescription(e.target.value)} data-testid="cr-description" />
      </label>
      <div className="field">Reviewers
        <div className="col" style={{ gap: 6, marginTop: 4 }}>
          {others.map((u) => (
            <label key={u.id} className="toggle" style={{ fontSize: 13.5 }}>
              <input type="checkbox" checked={reviewers.includes(u.id)} onChange={(e) => setReviewers((r) => e.target.checked ? [...r, u.id] : r.filter((x) => x !== u.id))} data-testid={`reviewer-${u.id}`} />
              <Avatar user={u} size="sm" /> {u.name} <span className="muted">· {u.title}</span>
            </label>
          ))}
        </div>
      </div>
      <div className="small muted">Checks run automatically when the request opens and on every new version.</div>
    </Modal>
  );
}

export { StatusPill };
