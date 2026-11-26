import { useRef, useState } from 'react';
import { Link, useParams } from 'react-router-dom';
import { CheckCircle2, GitPullRequest, MessageSquare, Upload, XCircle, Settings, Activity, FileStack } from 'lucide-react';
import { T } from '../../shared/glossary';
import { api, useApi } from '../api';
import { useCrumbs } from '../App';
import { ErrorBox, FileIcon, Loading, Modal, Person, StatusPill, Time, plural, useSession, useToast } from '../components/ui';
import { EventLine } from '../components/Timeline';

export function WorkspacePage() {
  const { id } = useParams();
  const { data, error, reload } = useApi<any>(`/workspaces/${id}`);
  const [tab, setTab] = useState<'files' | 'requests' | 'activity' | 'settings'>('files');
  const [filter, setFilter] = useState<'open' | 'merged' | 'closed'>('open');
  const [adding, setAdding] = useState(false);
  useCrumbs(data ? [{ label: data.workspace.name }] : null);
  if (error) return <div className="page"><ErrorBox error={error} /></div>;
  if (!data) return <div className="page"><Loading /></div>;
  const w = data.workspace;
  const reqs = data.requests.filter((r: any) => r.status === filter);
  const count = (s: string) => data.requests.filter((r: any) => r.status === s).length;
  return (
    <div className="page">
      <div className="ph">
        <div className="grow">
          <h1>{w.name}</h1>
          <div className="sub">{w.description}</div>
        </div>
        <div className="actions"><button className="btn" onClick={() => setAdding(true)}><Upload size={15} /> Add a file</button></div>
      </div>
      <div className="tabs">
        <button className={`tab ${tab === 'files' ? 'active' : ''}`} onClick={() => setTab('files')}><FileStack size={15} /> Files <span className="count">{data.files.length}</span></button>
        <button className={`tab ${tab === 'requests' ? 'active' : ''}`} onClick={() => setTab('requests')} data-testid="tab-requests"><GitPullRequest size={15} /> {T.changeRequests} <span className="count">{count('open')}</span></button>
        <button className={`tab ${tab === 'activity' ? 'active' : ''}`} onClick={() => setTab('activity')}><Activity size={15} /> Activity</button>
        <button className={`tab ${tab === 'settings' ? 'active' : ''}`} onClick={() => setTab('settings')}><Settings size={15} /> Rules</button>
      </div>

      {tab === 'files' && (
        <div className="card">
          <div className="list">
            {data.files.map((f: any) => (
              <Link key={f.id} to={`/f/${f.id}`} className="list-item" style={{ color: 'inherit', textDecoration: 'none' }} data-testid="file-row">
                <FileIcon kind={f.kind} />
                <div className="grow">
                  <div className="bold">{f.name}</div>
                  <div className="small muted mt-sm">
                    {T.main} · version {f.main.number} · updated <Time iso={f.main.created_at} /> by <Person id={f.main.author_id} withAvatar={false} />
                  </div>
                </div>
                <div className="row small muted" style={{ gap: 14 }}>
                  {f.openRequests > 0 && <span className="tag ok"><GitPullRequest size={11} /> {plural(f.openRequests, 'open request')}</span>}
                  {f.activeDrafts > 0 && <span className="tag">{plural(f.activeDrafts, 'active draft')}</span>}
                </div>
              </Link>
            ))}
          </div>
        </div>
      )}

      {tab === 'requests' && (
        <div className="card">
          <div className="card-h">
            {(['open', 'merged', 'closed'] as const).map((s) => (
              <button key={s} className={`btn sm ${filter === s ? 'primary' : 'ghost'}`} onClick={() => setFilter(s)}>
                {s === 'open' ? 'Open' : s === 'merged' ? 'Merged' : 'Closed'} ({count(s)})
              </button>
            ))}
          </div>
          <div className="list">
            {reqs.length === 0 && <div className="empty">Nothing here.</div>}
            {reqs.map((r: any) => <RequestRow key={r.id} r={r} />)}
          </div>
        </div>
      )}

      {tab === 'activity' && (
        <div className="card"><div className="card-b col" style={{ gap: 2 }}>
          {data.activity.map((e: any) => <EventLine key={e.id} e={e} showContext />)}
        </div></div>
      )}

      {tab === 'settings' && <RulesCard w={w} onSaved={reload} />}
      {adding && <AddFileModal wid={w.id} onClose={() => setAdding(false)} onDone={() => { setAdding(false); reload(); }} />}
    </div>
  );
}

export function RequestRow({ r }: { r: any }) {
  return (
    <div className="list-item" data-testid="request-row">
      <StatusPill status={r.status} />
      <div className="grow" style={{ minWidth: 0 }}>
        <Link to={`/cr/${r.id}`} className="bold" style={{ color: 'var(--text)' }}>{r.title}</Link>
        <div className="small muted mt-sm row" style={{ gap: 6, flexWrap: 'wrap' }}>
          <span>#{r.number}</span>·<FileIcon kind={r.file.kind} small /><span>{r.file.name}</span>·
          <span>opened <Time iso={r.created_at} /> by <Person id={r.author_id} withAvatar={false} /></span>
        </div>
      </div>
      <div className="row small muted" style={{ gap: 12 }}>
        {r.checks.total > 0 && (r.checks.failed ? <span title="Checks failing"><XCircle size={15} color="var(--bad)" /></span> : <span title="Checks passing"><CheckCircle2 size={15} color="var(--ok)" /></span>)}
        {r.status === 'open' && <span className={`tag ${r.approvals >= r.required ? 'ok' : ''}`}>{r.approvals}/{r.required} approvals</span>}
        {r.comments > 0 && <span className="row" style={{ gap: 4 }}><MessageSquare size={14} /> {r.comments}</span>}
      </div>
    </div>
  );
}

function RulesCard({ w, onSaved }: { w: any; onSaved: () => void }) {
  const toast = useToast();
  const { boot } = useSession();
  const [s, setS] = useState({ requiredApprovals: w.required_approvals, requireChecks: !!w.require_checks, dismissStale: !!w.dismiss_stale_approvals, impactBps: w.impact_bps ?? '', impactApprover: w.impact_approver ?? '' });
  const save = async () => {
    try { await api(`/workspaces/${w.id}/settings`, { method: 'PATCH', body: { ...s, impactBps: s.impactBps === '' ? null : Number(s.impactBps), impactApprover: s.impactApprover || null } }); toast('ok', 'Rules saved'); onSaved(); }
    catch (e) { toast('error', (e as Error).message); }
  };
  return (
    <div className="card">
      <div className="card-h"><h3>Rules for merging into {T.main}</h3></div>
      <div className="card-b col" style={{ gap: 16, maxWidth: 560 }}>
        <div className="banner info small">{T.main} is protected: it can only change through an approved {T.changeRequest.toLowerCase()}. The author can never approve their own request.</div>
        <label className="field">Required approvals
          <select className="select" value={s.requiredApprovals} onChange={(e) => setS({ ...s, requiredApprovals: +e.target.value })}>
            {[1, 2, 3].map((n) => <option key={n} value={n}>{n}</option>)}
          </select>
        </label>
        <label className="toggle"><input type="checkbox" checked={s.requireChecks} onChange={(e) => setS({ ...s, requireChecks: e.target.checked })} /> Checks must pass before merging</label>
        <label className="toggle"><input type="checkbox" checked={s.dismissStale} onChange={(e) => setS({ ...s, dismissStale: e.target.checked })} /> Dismiss approvals when a new version is added</label>
        <div className="hr" />
        <div className="bold">Sign-off by impact</div>
        <div className="small muted" style={{ marginTop: -8 }}>Route big moves in the key outputs (set on each workbook’s Key outputs tab) to a named senior person. Applies to outputs shown as percentages, such as IRR; checked again on the final merged numbers.</div>
        <div className="row" style={{ flexWrap: 'wrap' }}>
          <span>A move of more than</span>
          <input className="input" style={{ width: 90 }} type="number" min={1} value={s.impactBps} onChange={(e) => setS({ ...s, impactBps: e.target.value })} placeholder="off" data-testid="rule-bps" />
          <span>bps needs approval from</span>
          <select className="select" style={{ width: 260 }} value={s.impactApprover} onChange={(e) => setS({ ...s, impactApprover: e.target.value })} data-testid="rule-approver">
            <option value="">(nobody: rule off)</option>
            {boot?.users.map((u) => <option key={u.id} value={u.id}>{u.name} · {u.title}</option>)}
          </select>
        </div>
        <div><button className="btn primary" onClick={save}>Save rules</button></div>
      </div>
    </div>
  );
}

function AddFileModal({ wid, onClose, onDone }: { wid: number; onClose: () => void; onDone: () => void }) {
  const toast = useToast();
  const { refreshBoot } = useSession();
  const [file, setFile] = useState<File | null>(null);
  const [busy, setBusy] = useState(false);
  const input = useRef<HTMLInputElement>(null);
  const submit = async () => {
    if (!file) return;
    setBusy(true);
    const form = new FormData();
    form.append('file', file);
    form.append('message', 'First version');
    try { await api(`/workspaces/${wid}/files`, { form }); toast('ok', `${file.name} added to ${T.main}`); refreshBoot(); onDone(); }
    catch (e) { toast('error', (e as Error).message); } finally { setBusy(false); }
  };
  return (
    <Modal title="Add a file" onClose={onClose} footer={<><button className="btn" onClick={onClose}>Cancel</button><button className="btn primary" disabled={!file || busy} onClick={submit}>Add file</button></>}>
      <div className="dropzone" onClick={() => input.current?.click()}>
        <Upload size={20} /><div className="mt-sm">{file ? file.name : 'Choose an Excel workbook (.xlsx) or Word document (.docx)'}</div>
        <input ref={input} type="file" accept=".xlsx,.docx" hidden onChange={(e) => setFile(e.target.files?.[0] ?? null)} />
      </div>
      <div className="small muted">The file becomes version 1 of {T.main}. Later changes go through drafts and change requests.</div>
    </Modal>
  );
}
