import { useMemo, useState } from 'react';
import { Link, useNavigate, useParams, useSearchParams } from 'react-router-dom';
import {
  AlertTriangle, ArrowRight, Check, CheckCircle2, CircleDashed, Download, GitBranch, GitMerge, Loader2, MessageSquare,
  RefreshCw, ShieldCheck, XCircle, FileDiff, MinusCircle, RotateCcw, FileCheck2,
} from 'lucide-react';
import { T } from '../../shared/glossary';
import { api, downloadUrl, useApi } from '../api';
import { useCrumbs } from '../App';
import { Avatar, ErrorBox, FileIcon, Loading, Modal, Person, StatusPill, Time, plural, useSession, useToast } from '../components/ui';
import { Conversation } from '../components/Timeline';
import { NewComment, type Thread } from '../components/Comments';
import { XlsxDiffView } from '../components/XlsxDiff';
import { DocDiffView } from '../components/DocDiff';
import { ImpactPanel } from '../components/Impact';
import { InteractionNotice } from '../components/Interactions';

export function ChangeRequestPage({ tab }: { tab: 'conversation' | 'changes' }) {
  const { id } = useParams();
  const { data, error, reload } = useApi<any>(`/change-requests/${id}`);
  const { userId } = useSession();
  const [reviewing, setReviewing] = useState<null | 'approved' | 'changes_requested'>(null);
  useCrumbs(data ? [
    { label: data.workspace.name, to: `/w/${data.workspace.id}` },
    { label: data.file.name, to: `/f/${data.file.id}` },
    { label: `${T.changeRequest} #${data.cr.number}` },
  ] : null);
  if (error) return <div className="page"><ErrorBox error={error} /></div>;
  if (!data) return <div className="page"><Loading /></div>;
  const cr = data.cr;
  const isAuthor = cr.author_id === userId;
  const open = cr.status === 'open';
  return (
    <div className={`page ${tab === 'changes' ? 'wide' : ''}`}>
      <div className="ph" style={{ marginBottom: 12 }}>
        <div className="grow" style={{ minWidth: 0 }}>
          <div className="title-row"><h1 data-testid="cr-title-h">{cr.title} <span className="cr-num">#{cr.number}</span></h1></div>
          <div className="sub">
            <StatusPill status={cr.status} />
            <span><Person id={cr.author_id} withAvatar={false} /> {cr.status === 'merged' ? 'merged' : 'wants to merge'} {plural(data.versions.length, 'version')} from the draft <Link to={`/d/${data.draft.id}`}><GitBranch size={12} /> {data.draft.name}</Link> into <span className="tag main">{T.main}</span> of</span>
            <Link to={`/f/${data.file.id}`} className="row" style={{ gap: 5 }}><FileIcon kind={data.file.kind} small /> {data.file.name}</Link>
          </div>
        </div>
        <div className="actions">
          {data.file.kind === 'docx' && <a className="btn" href={`/api/change-requests/${cr.id}/redline`} data-testid="redline-button" title="Word document with these changes as tracked changes"><Download size={15} /> Redline (.docx)</a>}
          <Link className="btn" to={`/cr/${cr.id}/evidence`} data-testid="evidence-button"><FileCheck2 size={15} /> Evidence pack</Link>
        </div>
        {open && !isAuthor && (
          <div className="actions" style={{ marginLeft: 0 }}>
            <button className="btn" onClick={() => setReviewing('changes_requested')} data-testid="request-changes"><XCircle size={15} /> {T.requestChanges}</button>
            <button className="btn ok" onClick={() => setReviewing('approved')} data-testid="approve"><Check size={15} /> {T.approve}</button>
          </div>
        )}
      </div>
      <div className="tabs">
        <Link to={`/cr/${cr.id}`} className={`tab ${tab === 'conversation' ? 'active' : ''}`}><MessageSquare size={15} /> Conversation <span className="count">{data.threads.length}</span></Link>
        <Link to={`/cr/${cr.id}/changes`} className={`tab ${tab === 'changes' ? 'active' : ''}`} data-testid="tab-changes"><FileDiff size={15} /> Changes <span className="count">{changeCount(data)}</span></Link>
        <span className="grow" />
        <span className="small muted" style={{ alignSelf: 'center' }}>{data.summary}</span>
      </div>
      {tab === 'conversation' ? <ConversationTab data={data} reload={reload} isAuthor={isAuthor} /> : <ChangesTab data={data} reload={reload} />}
      {reviewing && <ReviewModal crId={cr.id} initial={reviewing} onClose={() => setReviewing(null)} onDone={() => { setReviewing(null); reload(); }} />}
    </div>
  );
}

function changeCount(data: any) {
  const c = data.counts ?? {};
  if (data.file.kind === 'xlsx') return (c.input ?? 0) + (c.formula ?? 0) + (c.rowsInserted ?? 0) + (c.rowsDeleted ?? 0) + (c.colsInserted ?? 0) + (c.colsDeleted ?? 0) + (c.format ?? 0);
  return (c.modified ?? 0) + (c.inserted ?? 0) + (c.deleted ?? 0);
}

// ------------------------------------------------------------------ conversation

function ConversationTab({ data, reload, isAuthor }: { data: any; reload: () => void; isAuthor: boolean }) {
  const nav = useNavigate();
  const { users, me } = useSession();
  const cr = data.cr;
  const jump = (t: Thread) => {
    const a = t.anchor!;
    nav(`/cr/${cr.id}/changes?${a.sheet ? `sheet=${encodeURIComponent(a.sheet)}&r=${a.r}&c=${a.c}` : `block=${a.block}`}`);
  };
  return (
    <div className="grid-2">
      <div className="col gap-lg" style={{ minWidth: 0 }}>
        <ImpactPanel impact={data.impact} rule={data.rule} title={data.cr.status === 'merged' ? 'What this did to the outputs' : 'What this does to the outputs'} />
        <div className="tl-item" style={{ paddingTop: 0 }}>
          <Avatar user={users[cr.author_id]} size="lg" />
          <div className="comment-card grow" style={{ marginTop: 0 }}>
            <div className="ch"><Person id={cr.author_id} withAvatar={false} /> <span className="muted">opened <Time iso={cr.created_at} /></span></div>
            <div className="cb">{cr.description || <span className="muted">No description provided.</span>}</div>
          </div>
        </div>
        <SummaryCard data={data} />
        <ChecksCard data={data} reload={reload} />
        <Conversation events={data.timeline} threads={data.threads} onChanged={reload} onJump={jump} canWrite />
        <MergeBox data={data} reload={reload} />
        {cr.status === 'open' && (
          <div className="tl-item">
            <Avatar user={me} size="lg" />
            <div className="card grow"><div className="card-b"><NewComment crId={cr.id} anchor={null} onPosted={reload} placeholder={isAuthor ? 'Add a note for reviewers…' : 'Leave a general comment… (to comment on a specific cell or paragraph, use the Changes tab)'} /></div></div>
          </div>
        )}
      </div>
      <Sidebar data={data} />
    </div>
  );
}

function SummaryCard({ data }: { data: any }) {
  const c = data.counts;
  const cr = data.cr;
  const xl = data.file.kind === 'xlsx';
  const stats = xl
    ? [
      { n: c.input, l: T.input, sw: 'input' },
      { n: c.formula, l: T.formula, sw: 'formula' },
      { n: c.recalc, l: T.recalc, sw: 'recalc' },
      { n: `${c.rowsInserted + c.colsInserted > 0 ? '+' + (c.rowsInserted + c.colsInserted) : 0}${c.rowsDeleted + c.colsDeleted > 0 ? ' / −' + (c.rowsDeleted + c.colsDeleted) : ''}`, l: 'Rows / columns', sw: 'ins' },
    ]
    : [
      { n: c.modified, l: 'Paragraphs changed', sw: 'input' },
      { n: c.inserted, l: 'Paragraphs added', sw: 'ins' },
      { n: c.deleted, l: 'Paragraphs removed', sw: 'del' },
      { n: `+${c.wordsAdded} / −${c.wordsRemoved}`, l: 'Words', sw: 'recalc' },
    ];
  return (
    <div className="card" data-testid="summary-card">
      <div className="card-h"><FileDiff size={16} /><h3 className="grow">What changed</h3><Link className="btn sm primary" to={`/cr/${cr.id}/changes`}>Review changes <ArrowRight size={13} /></Link></div>
      <div className="card-b col">
        <div className="bold" data-testid="summary-text">{data.summary}</div>
        <div className="stat-grid">{stats.map((s) => <div key={s.l} className="stat"><div className="n">{s.n}</div><div className="l"><i className={`swatch ${s.sw}`} />{s.l}</div></div>)}</div>
        <div className="small muted">Compared with {T.main} version {data.base.number} (the {T.startingPoint} of the draft){data.merge.mainMoved && cr.status === 'open' ? `. ${T.main} is now at version ${data.main.number}.` : '.'}</div>
      </div>
    </div>
  );
}

function CheckIcon({ status }: { status: string }) {
  if (status === 'passed') return <CheckCircle2 className="check-ic passed" />;
  if (status === 'failed') return <XCircle className="check-ic failed" />;
  if (status === 'running') return <Loader2 className="check-ic running spin" />;
  return <MinusCircle className="check-ic neutral" />;
}

function ChecksCard({ data, reload }: { data: any; reload: () => void }) {
  const toast = useToast();
  const [open, setOpen] = useState<Record<string, boolean>>({});
  const checks = data.checks as any[];
  const failed = checks.filter((c) => c.status === 'failed').length;
  const rerun = async () => { try { await api(`/change-requests/${data.cr.id}/rerun-checks`, { body: {} }); reload(); toast('ok', 'Checks re-run'); } catch (e) { toast('error', (e as Error).message); } };
  return (
    <div className="card" data-testid="checks-card">
      <div className="card-h">
        <ShieldCheck size={16} />
        <h3 className="grow">{T.checks} <span className="muted small" style={{ fontWeight: 400 }}>on draft version {data.head.number}</span></h3>
        {checks.length > 0 && (failed ? <span className="tag bad">{failed} failing</span> : <span className="tag ok">all passing</span>)}
        {data.cr.status === 'open' && <button className="btn sm ghost" onClick={rerun} title="Run again"><RefreshCw size={13} /></button>}
      </div>
      <div>
        {checks.length === 0 && <div className="empty small">No checks have run.</div>}
        {checks.map((c) => (
          <div key={c.id} className="check-row">
            <CheckIcon status={c.status} />
            <div className="grow">
              <div className="row" style={{ gap: 8 }}><b>{c.name}</b><span className="muted small">{c.summary}</span></div>
              {c.details?.length > 0 && (
                <>
                  <button className="btn ghost sm" style={{ padding: '2px 0' }} onClick={() => setOpen((o) => ({ ...o, [c.id]: !o[c.id] }))}>{open[c.id] ? 'Hide' : 'Show'} {c.details.length} finding{c.details.length === 1 ? '' : 's'}</button>
                  {open[c.id] && c.details.map((d: any, i: number) => (
                    <div key={i} className="finding">
                      {d.sheet ? <Link to={`/cr/${data.cr.id}/changes?sheet=${encodeURIComponent(d.sheet)}&addr=${d.addr}`}>{d.location}</Link> : d.block !== undefined ? <Link to={`/cr/${data.cr.id}/changes?block=${d.block}`}>{d.location}</Link> : d.location}: {d.message}
                    </div>
                  ))}
                </>
              )}
            </div>
            <span className="tiny muted nowrap">{c.runner}</span>
          </div>
        ))}
      </div>
    </div>
  );
}

function MergeBox({ data, reload }: { data: any; reload: () => void }) {
  const toast = useToast();
  const nav = useNavigate();
  const [busy, setBusy] = useState(false);
  const cr = data.cr;
  if (cr.status === 'merged') {
    return (
      <div className="merge-box" data-testid="merge-box">
        <div className="mb-row">
          <span className="mb-ic merged"><GitMerge size={16} /></span>
          <div className="grow">
            <b>Merged into {T.main} as version {data.mergedVersion?.number}</b>
            <div className="small muted mt-sm">by <Person id={cr.merged_by} withAvatar={false} /> <Time iso={cr.merged_at} /></div>
          </div>
          {data.mergedVersion && <a className="btn sm" href={downloadUrl(data.mergedVersion.id)}><Download size={13} /> Download merged file</a>}
        </div>
        {data.mergeRecord?.self_check && <div className="mb-row"><VerifiedLine rec={data.mergeRecord} /></div>}
      </div>
    );
  }
  if (cr.status === 'closed') {
    const reopen = async () => { try { await api(`/change-requests/${cr.id}/reopen`, { body: {} }); reload(); } catch (e) { toast('error', (e as Error).message); } };
    return (
      <div className="merge-box"><div className="mb-row"><span className="mb-ic muted"><XCircle size={16} /></span><div className="grow"><b>Closed without merging</b></div><button className="btn sm" onClick={reopen}><RotateCcw size={13} /> Reopen</button></div></div>
    );
  }
  const approvalsOk = data.approvals >= data.required;
  const changesRequested = data.reviewers.filter((r: any) => r.state === 'changes_requested');
  const checks = data.checks as any[];
  const checksFailed = checks.filter((c) => c.status === 'failed');
  const checksOk = !data.requireChecks || (checks.length > 0 && checksFailed.length === 0);
  const conflicts = data.merge.conflicts as number;
  const otherBlockers = (data.blockers as string[]).length > 0;
  const merge = async () => {
    setBusy(true);
    try {
      const v = await api(`/change-requests/${cr.id}/merge`, { body: { resolutions: {} } });
      toast('ok', `Merged into ${T.main} as version ${v.number}`);
      reload();
    } catch (e: any) {
      if (e.body?.conflicts) nav(`/cr/${cr.id}/merge`);
      else toast('error', e.message);
    } finally { setBusy(false); }
  };
  const close = async () => { try { await api(`/change-requests/${cr.id}/close`, { body: {} }); reload(); } catch (e) { toast('error', (e as Error).message); } };
  return (
    <div className="merge-box" data-testid="merge-box">
      <div className="mb-row">
        <span className={`mb-ic ${changesRequested.length ? 'bad' : approvalsOk ? 'ok' : 'warn'}`}>{approvalsOk && !changesRequested.length ? <Check size={16} /> : <AlertTriangle size={16} />}</span>
        <div className="grow">
          <b>{changesRequested.length ? 'Changes requested' : approvalsOk ? 'Approved' : 'Review required'}</b>
          <div className="small muted mt-sm">
            {changesRequested.length ? <>{changesRequested.map((r: any) => <Person key={r.user_id} id={r.user_id} withAvatar={false} />)} asked for changes.</>
              : `${data.approvals} of ${data.required} required approval${data.required === 1 ? '' : 's'}. The author cannot approve their own request.`}
          </div>
        </div>
      </div>
      {data.requireChecks && (
        <div className="mb-row">
          <span className={`mb-ic ${checksOk ? 'ok' : 'bad'}`}>{checksOk ? <Check size={16} /> : <XCircle size={16} />}</span>
          <div className="grow"><b>{checksOk ? 'All checks passed' : `${checksFailed.length} check${checksFailed.length === 1 ? '' : 's'} failing`}</b><div className="small muted mt-sm">Checks must pass before merging (workspace rule).</div></div>
        </div>
      )}
      {data.rule?.applies && data.rule.triggered.length > 0 && (
        <div className="mb-row" data-testid="rule-row">
          <span className={`mb-ic ${data.rule.satisfied ? 'ok' : 'warn'}`}>{data.rule.satisfied ? <Check size={16} /> : <AlertTriangle size={16} />}</span>
          <div className="grow">
            <b>{data.rule.satisfied ? `Signed off by ${data.rule.approverName}` : `Needs sign-off from ${data.rule.approverName}`}</b>
            <div className="small muted mt-sm">
              {data.rule.triggered.map((t: any) => `${t.label} ${t.deltaText}`).join(', ')}. Workspace rule: a move of more than {data.rule.bps} bps in a key output needs approval from {data.rule.approverName}{data.rule.approverTitle ? ` (${data.rule.approverTitle})` : ''}, checked again on the final merged numbers.
            </div>
          </div>
        </div>
      )}
      {data.interactions && (
        <div className="mb-row">
          <span className="mb-ic warn"><AlertTriangle size={16} /></span>
          <InteractionNotice data={data.interactions} compact />
        </div>
      )}
      {data.writerPlan?.writer === 'rebuild' && (
        <div className="mb-row" data-testid="rebuild-notice">
          <span className="mb-ic warn"><AlertTriangle size={16} /></span>
          <div className="grow"><b>The merged file will be rebuilt, not patched</b><div className="small muted mt-sm">{data.writerPlan.notices.join(' ')}</div></div>
        </div>
      )}
      <div className="mb-row">
        <span className={`mb-ic ${conflicts ? 'warn' : 'ok'}`}>{conflicts ? <AlertTriangle size={16} /> : <Check size={16} />}</span>
        <div className="grow">
          <b data-testid="merge-status">{conflicts ? `${plural(conflicts, 'conflict')} with ${T.main} need a decision` : data.merge.mainMoved ? `No conflicts with ${T.main}` : `${T.main} has not changed since this draft started`}</b>
          <div className="small muted mt-sm">
            {conflicts ? `${T.main} changed some of the same cells or paragraphs after this draft started (${plural(data.merge.mainVersionsSince, 'newer version')}). Everything else will be combined automatically.`
              : data.merge.mainMoved ? `${T.main} has ${plural(data.merge.mainVersionsSince, 'newer version')}; both sets of changes will be combined automatically.`
                : 'The draft will become the new version of Main as it is.'}
          </div>
        </div>
      </div>
      <div className="mb-row" style={{ background: 'var(--surface-2)' }}>
        {conflicts ? (
          <Link className="btn merge" to={`/cr/${cr.id}/merge`} data-testid="resolve-conflicts"><GitMerge size={15} /> Resolve conflicts{otherBlockers ? '' : ' and merge'}</Link>
        ) : (
          <button className="btn merge" disabled={otherBlockers || busy} onClick={merge} data-testid="merge-button"><GitMerge size={15} /> {busy ? 'Merging…' : T.merge}</button>
        )}
        <span className="grow small muted" style={{ alignSelf: 'center' }}>{otherBlockers ? (data.blockers as string[]).join(' ') : ''}</span>
        <button className="btn sm ghost" onClick={close}>Close request</button>
      </div>
    </div>
  );
}

function Sidebar({ data }: { data: any }) {
  const icon = (s: string) => s === 'approved' ? <CheckCircle2 size={16} color="var(--ok)" /> : s === 'changes_requested' ? <XCircle size={16} color="var(--bad)" /> : s === 'dismissed' ? <CircleDashed size={16} color="var(--muted)" /> : <CircleDashed size={16} color="#d4a72c" />;
  const label = (s: string) => s === 'approved' ? 'Approved' : s === 'changes_requested' ? 'Requested changes' : s === 'dismissed' ? 'Approval dismissed (new version)' : 'Waiting for review';
  return (
    <div>
      <div className="sidebar-section">
        <h4>Reviewers <span className="tiny">{data.approvals}/{data.required} approvals</span></h4>
        {data.reviewers.length === 0 && <div className="small muted">No reviewers yet</div>}
        {data.reviewers.map((r: any) => (
          <div key={r.user_id} style={{ marginBottom: 10 }} data-testid={`reviewer-state-${r.user_id}`}>
            <div className="row small">
              <Person id={r.user_id} />
              <span className="grow" />
              <span title={label(r.state)}>{icon(r.state)}</span>
            </div>
            {r.state === 'approved' && <div className="tiny muted" style={{ marginLeft: 26 }} title={r.version_sha}>approved draft v{r.version_number} · sha-256 {r.version_sha?.slice(0, 10)}…{r.stale ? ' · out of date: the draft changed since' : ''}</div>}
            {r.state === 'dismissed' && <div className="tiny muted" style={{ marginLeft: 26 }}>{r.dismissed_reason}</div>}
            {r.requiredByRule && <div className="tiny warn-text" style={{ marginLeft: 26 }}>required by the impact rule</div>}
          </div>
        ))}
      </div>
      <div className="sidebar-section">
        <h4>Draft</h4>
        <div className="small col" style={{ gap: 6 }}>
          <Link to={`/d/${data.draft.id}`}><GitBranch size={12} /> {data.draft.name}</Link>
          <span className="muted">Started from {T.main} version {data.base.number}</span>
          <span className="muted">Latest: draft version {data.head.number}</span>
        </div>
      </div>
      <div className="sidebar-section">
        <h4>Downloads</h4>
        <div className="col small" style={{ gap: 6 }}>
          <a href={downloadUrl(data.base.id)}><Download size={12} /> Starting point ({T.main} v{data.base.number})</a>
          <a href={downloadUrl(data.head.id)}><Download size={12} /> Latest draft version</a>
          {data.mergedVersion && <a href={downloadUrl(data.mergedVersion.id)}><Download size={12} /> Merged result ({T.main} v{data.mergedVersion.number})</a>}
        </div>
      </div>
      <div className="sidebar-section">
        <h4>Rules</h4>
        <div className="small muted col" style={{ gap: 4 }}>
          <span>{plural(data.required, 'approval')} required</span>
          <span>{data.requireChecks ? 'Checks must pass' : 'Checks are advisory'}</span>
          <span>Authors cannot approve their own request</span>
        </div>
      </div>
    </div>
  );
}

// ------------------------------------------------------------------ changes tab

function ChangesTab({ data, reload }: { data: any; reload: () => void }) {
  const [params] = useSearchParams();
  const { data: d, error, reload: reloadDiff } = useApi<any>(`/change-requests/${data.cr.id}/diff`);
  const focus = useMemo(() => {
    const sheet = params.get('sheet');
    if (!sheet) return null;
    let r = Number(params.get('r')), c = Number(params.get('c'));
    const addr = params.get('addr');
    if (addr) {
      const m = /^([A-Z]+)(\d+)$/.exec(addr);
      if (m) { r = +m[2]; c = m[1].split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0); }
    }
    return { sheet, r, c };
  }, [params]);
  if (error) return <ErrorBox error={error} />;
  if (!d) return <Loading label="Comparing versions…" />;
  const refresh = () => { reloadDiff(); reload(); };
  const impactBar = data.impact ? <div className="mb"><ImpactPanel impact={data.impact} rule={data.rule} compact /></div> : null;
  const canComment = data.cr.status === 'open';
  if (d.kind === 'docx') {
    const b = params.get('block');
    return <DocDiffView diff={d.diff} before={d.before} after={d.after} threads={d.threads} crId={data.cr.id} canComment={canComment} onThreadsChanged={refresh} initialBlock={b !== null ? Number(b) : null} />;
  }
  return <>{impactBar}<XlsxDiffView diff={d.diff} before={d.before} after={d.after} threads={d.threads} crId={data.cr.id} canComment={canComment} onThreadsChanged={refresh} initialFocus={focus} /></>;
}

function ReviewModal({ crId, initial, onClose, onDone }: { crId: number; initial: 'approved' | 'changes_requested'; onClose: () => void; onDone: () => void }) {
  const toast = useToast();
  const [state, setState] = useState(initial);
  const [body, setBody] = useState('');
  const [busy, setBusy] = useState(false);
  const submit = async () => {
    setBusy(true);
    try {
      await api(`/change-requests/${crId}/reviews`, { body: { state, body } });
      toast('ok', state === 'approved' ? 'Approved' : 'Changes requested');
      onDone();
    } catch (e) { toast('error', (e as Error).message); setBusy(false); }
  };
  return (
    <Modal title="Submit your review" onClose={onClose} footer={<><button className="btn" onClick={onClose}>Cancel</button><button className={`btn ${state === 'approved' ? 'ok' : 'primary'}`} disabled={busy || (state === 'changes_requested' && !body.trim())} onClick={submit} data-testid="submit-review">{state === 'approved' ? <><Check size={15} /> Approve</> : 'Request changes'}</button></>}>
      <div className="col" style={{ gap: 8 }}>
        <label className="toggle" style={{ fontSize: 14 }}><input type="radio" checked={state === 'approved'} onChange={() => setState('approved')} /> <b>{T.approve}</b> <span className="muted">These changes can be merged into {T.main}.</span></label>
        <label className="toggle" style={{ fontSize: 14 }}><input type="radio" checked={state === 'changes_requested'} onChange={() => setState('changes_requested')} /> <b>{T.requestChanges}</b> <span className="muted">Blocks merging until addressed.</span></label>
      </div>
      <textarea className="textarea" placeholder={state === 'approved' ? 'Optional note' : 'What needs to change?'} value={body} onChange={(e) => setBody(e.target.value)} data-testid="review-body" />
    </Modal>
  );
}

export function VerifiedLine({ rec }: { rec: any }) {
  const sc = rec.self_check;
  if (!sc) return null;
  if (!sc.ok) return <div className="notice grow"><XCircle size={16} /> <div><b>Merge refused by its self-check.</b> {sc.residue?.[0]}</div></div>;
  const c = sc.confirmed;
  return (
    <div className="verified grow" data-testid="merge-verified">
      <ShieldCheck size={16} style={{ flex: 'none', marginTop: 1 }} />
      <div>
        <b>Merge verified.</b>{' '}
        {sc.note ?? `The merged file was re-read and compared with both sides: ${c.fromDraft} change${c.fromDraft === 1 ? '' : 's'} from the draft and ${c.fromMain} from Main are present${c.decisions ? `, plus ${c.decisions} recorded decision${c.decisions === 1 ? '' : 's'}` : ''}, and nothing else differs.`}
        {' '}<span className="muted">{rec.writer === 'patch' ? 'Written by patching Main’s file: everything not edited is byte-for-byte unchanged.' : rec.writer === 'copy' ? '' : 'The file was rebuilt.'}</span>
        {rec.notices?.length > 0 && <div className="mt-sm">{rec.notices.join(' ')}</div>}
      </div>
    </div>
  );
}
