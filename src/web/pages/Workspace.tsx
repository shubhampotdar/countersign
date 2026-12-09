/** A workspace: its files, change requests, activity and the rules for merging into Main. */
import { useState, type ReactElement } from 'react';
import { Link, useParams } from 'react-router-dom';
import {
  Activity,
  CheckCircle2,
  FileStack,
  GitPullRequest,
  MessageSquare,
  Settings,
  Upload,
  XCircle,
} from 'lucide-react';
import type {
  ChangeRequestSummary,
  RequestStatus,
  WorkspaceFile,
  WorkspacePageData,
  WorkspaceRecord,
} from '../../shared/api-types';
import { T } from '../../shared/glossary';
import { api, errorMessage, useApi } from '../api';
import { FileDrop } from '../components/FileDrop';
import { KindChips } from '../components/Kinds';
import { EventLine } from '../components/Timeline';
import {
  ErrorBox,
  FileIcon,
  Loading,
  Modal,
  Person,
  StatusPill,
  TabButton,
  Time,
} from '../components/ui';
import { useCrumbs } from '../crumbs';
import { approvalCount, plural } from '../format';
import { useSession } from '../session';
import { useToast } from '../toast';

type WorkspaceTab = 'files' | 'requests' | 'activity' | 'settings';

const REQUEST_FILTERS: readonly RequestStatus[] = ['open', 'merged', 'closed'];
const FILTER_LABEL: Record<RequestStatus, string> = {
  open: 'Open',
  merged: 'Merged',
  closed: 'Closed',
};
/** The choices for how many approvals a merge needs. */
const APPROVAL_CHOICES = [1, 2, 3];

export function WorkspacePage(): ReactElement {
  const { id } = useParams();
  const { data, error, reload } = useApi<WorkspacePageData>(`/workspaces/${id}`);
  const [tab, setTab] = useState<WorkspaceTab>('files');
  const [filter, setFilter] = useState<RequestStatus>('open');
  const [adding, setAdding] = useState(false);
  useCrumbs(data ? [{ label: data.workspace.name }] : null);
  if (error) {
    return (
      <div className="page">
        <ErrorBox error={error} />
      </div>
    );
  }
  if (!data) {
    return (
      <div className="page">
        <Loading />
      </div>
    );
  }
  const { workspace } = data;
  const countOf = (status: RequestStatus): number =>
    data.requests.filter((r) => r.status === status).length;
  const shown = data.requests.filter((r) => r.status === filter);
  return (
    <div className="page">
      <div className="ph">
        <div className="grow">
          <h1>{workspace.name}</h1>
          <div className="sub">{workspace.description}</div>
        </div>
        <div className="actions">
          <button type="button" className="btn" onClick={() => setAdding(true)}>
            <Upload size={15} /> Add a file
          </button>
        </div>
      </div>
      <div className="tabs">
        <TabButton tab="files" current={tab} onSelect={setTab}>
          <FileStack size={15} /> Files <span className="count">{data.files.length}</span>
        </TabButton>
        <TabButton tab="requests" current={tab} onSelect={setTab} testId="tab-requests">
          <GitPullRequest size={15} /> {T.changeRequests}{' '}
          <span className="count">{countOf('open')}</span>
        </TabButton>
        <TabButton tab="activity" current={tab} onSelect={setTab}>
          <Activity size={15} /> Activity
        </TabButton>
        <TabButton tab="settings" current={tab} onSelect={setTab}>
          <Settings size={15} /> Rules
        </TabButton>
      </div>

      {tab === 'files' ? (
        <div className="card">
          <div className="list">
            {data.files.map((file) => (
              <FileRow key={file.id} file={file} />
            ))}
          </div>
        </div>
      ) : null}

      {tab === 'requests' ? (
        <div className="card">
          <div className="card-h">
            {REQUEST_FILTERS.map((status) => (
              <button
                type="button"
                key={status}
                className={`btn sm ${filter === status ? 'primary' : 'ghost'}`}
                onClick={() => setFilter(status)}
              >
                {FILTER_LABEL[status]} ({countOf(status)})
              </button>
            ))}
          </div>
          <div className="list">
            {shown.length === 0 ? <div className="empty">Nothing here.</div> : null}
            {shown.map((request) => (
              <RequestRow key={request.id} request={request} />
            ))}
          </div>
        </div>
      ) : null}

      {tab === 'activity' ? (
        <div className="card">
          <div className="card-b col" style={{ gap: 2 }}>
            {data.activity.map((event) => (
              <EventLine key={event.id} e={event} showContext />
            ))}
          </div>
        </div>
      ) : null}

      {tab === 'settings' ? <RulesCard workspace={workspace} onSaved={reload} /> : null}
      {adding ? (
        <AddFileModal
          workspaceId={workspace.id}
          onClose={() => setAdding(false)}
          onDone={() => {
            setAdding(false);
            reload();
          }}
        />
      ) : null}
    </div>
  );
}

function FileRow({ file }: { file: WorkspaceFile }): ReactElement {
  return (
    <Link
      to={`/f/${file.id}`}
      className="list-item"
      style={{ color: 'inherit', textDecoration: 'none' }}
      data-testid="file-row"
    >
      <FileIcon kind={file.kind} />
      <div className="grow">
        <div className="bold">{file.name}</div>
        <div className="small muted mt-sm">
          {T.main} · version {file.main.number} · updated <Time iso={file.main.created_at} /> by{' '}
          <Person id={file.main.author_id} withAvatar={false} />
        </div>
      </div>
      <div className="row small muted" style={{ gap: 14 }}>
        {file.openRequests > 0 ? (
          <span className="tag ok">
            <GitPullRequest size={11} /> {plural(file.openRequests, 'open request')}
          </span>
        ) : null}
        {file.activeDrafts > 0 ? (
          <span className="tag">{plural(file.activeDrafts, 'active draft')}</span>
        ) : null}
      </div>
    </Link>
  );
}

function ChecksIcon({ checks }: { checks: ChangeRequestSummary['checks'] }): ReactElement | null {
  if (checks.total === 0) return null;
  if (checks.failed) {
    return (
      <span title="Checks failing">
        <XCircle size={15} color="var(--bad)" />
      </span>
    );
  }
  return (
    <span title="Checks passing">
      <CheckCircle2 size={15} color="var(--ok)" />
    </span>
  );
}

function RequestRow({ request }: { request: ChangeRequestSummary }): ReactElement {
  const counts = request.diff.counts;
  return (
    <div className="list-item" data-testid="request-row">
      <StatusPill status={request.status} />
      <div className="grow" style={{ minWidth: 0 }}>
        <Link to={`/cr/${request.id}`} className="bold" style={{ color: 'var(--text)' }}>
          {request.title}
        </Link>
        <div className="small muted mt-sm row" style={{ gap: 6, flexWrap: 'wrap' }}>
          <span>#{request.number}</span>·<FileIcon kind={request.file.kind} small />
          <span>{request.file.name}</span>·
          <span>
            opened <Time iso={request.created_at} /> by{' '}
            <Person id={request.author_id} withAvatar={false} />
          </span>
        </div>
        {counts ? (
          <div className="mt-sm">
            <KindChips kind={request.file.kind} counts={counts} compact testId="row-kinds" />
          </div>
        ) : null}
      </div>
      <div className="row small muted" style={{ gap: 12 }}>
        <ChecksIcon checks={request.checks} />
        {request.status === 'open' ? (
          <span className={`tag ${request.approvals >= request.required ? 'ok' : ''}`}>
            {approvalCount(request.approvals, request.required)}
          </span>
        ) : null}
        {request.comments > 0 ? (
          <span className="row" style={{ gap: 4 }}>
            <MessageSquare size={14} /> {request.comments}
          </span>
        ) : null}
      </div>
    </div>
  );
}

interface RulesForm {
  requiredApprovals: number;
  requireChecks: boolean;
  dismissStale: boolean;
  /** as typed; empty turns the impact rule off */
  impactBps: string;
  /** a user id; empty turns the impact rule off */
  impactApprover: string;
}

function rulesForm(workspace: WorkspaceRecord): RulesForm {
  return {
    requiredApprovals: workspace.required_approvals,
    requireChecks: Boolean(workspace.require_checks),
    dismissStale: Boolean(workspace.dismiss_stale_approvals),
    impactBps: workspace.impact_bps === null ? '' : String(workspace.impact_bps),
    impactApprover: workspace.impact_approver ?? '',
  };
}

function RulesCard({
  workspace,
  onSaved,
}: {
  workspace: WorkspaceRecord;
  onSaved: () => void;
}): ReactElement {
  const toast = useToast();
  const { boot } = useSession();
  const [form, setForm] = useState(() => rulesForm(workspace));
  const update = (change: Partial<RulesForm>): void =>
    setForm((current) => ({ ...current, ...change }));
  const save = async (): Promise<void> => {
    try {
      await api(`/workspaces/${workspace.id}/settings`, {
        method: 'PATCH',
        body: {
          ...form,
          impactBps: form.impactBps === '' ? null : Number(form.impactBps),
          impactApprover: form.impactApprover || null,
        },
      });
      toast('ok', 'Rules saved');
      onSaved();
    } catch (e) {
      toast('error', errorMessage(e));
    }
  };
  return (
    <div className="card">
      <div className="card-h">
        <h3>Rules for merging into {T.main}</h3>
      </div>
      <div className="card-b col" style={{ gap: 16, maxWidth: 560 }}>
        <div className="banner info small">
          {T.main} is protected: it can only change through an approved{' '}
          {T.changeRequest.toLowerCase()}. The author can never approve their own request.
        </div>
        <label className="field">
          Required approvals
          <select
            className="select"
            value={form.requiredApprovals}
            onChange={(e) => update({ requiredApprovals: Number(e.target.value) })}
          >
            {APPROVAL_CHOICES.map((n) => (
              <option key={n} value={n}>
                {n}
              </option>
            ))}
          </select>
        </label>
        <label className="toggle">
          <input
            type="checkbox"
            checked={form.requireChecks}
            onChange={(e) => update({ requireChecks: e.target.checked })}
          />{' '}
          Checks must pass before merging
        </label>
        <label className="toggle">
          <input
            type="checkbox"
            checked={form.dismissStale}
            onChange={(e) => update({ dismissStale: e.target.checked })}
          />{' '}
          Dismiss approvals when a new version is added
        </label>
        <div className="hr" />
        <div className="bold">Sign-off by impact</div>
        <div className="small muted" style={{ marginTop: -8 }}>
          Route big moves in the key outputs (set on each workbook’s Key outputs tab) to a named
          senior person. Applies to outputs shown as percentages, such as IRR; checked again on the
          final merged numbers.
        </div>
        <div className="row" style={{ flexWrap: 'wrap' }}>
          <span>A move of more than</span>
          <input
            className="input"
            style={{ width: 90 }}
            type="number"
            min={1}
            value={form.impactBps}
            onChange={(e) => update({ impactBps: e.target.value })}
            placeholder="off"
            aria-label="Basis points"
            data-testid="rule-bps"
          />
          <span>bps needs approval from</span>
          <select
            className="select"
            style={{ width: 260 }}
            value={form.impactApprover}
            onChange={(e) => update({ impactApprover: e.target.value })}
            aria-label="Approver"
            data-testid="rule-approver"
          >
            <option value="">(nobody: rule off)</option>
            {boot?.users.map((u) => (
              <option key={u.id} value={u.id}>
                {u.name} · {u.title}
              </option>
            ))}
          </select>
        </div>
        <div>
          <button type="button" className="btn primary" onClick={save}>
            Save rules
          </button>
        </div>
      </div>
    </div>
  );
}

function AddFileModal({
  workspaceId,
  onClose,
  onDone,
}: {
  workspaceId: number;
  onClose: () => void;
  onDone: () => void;
}): ReactElement {
  const toast = useToast();
  const { refreshBoot } = useSession();
  const [file, setFile] = useState<File | null>(null);
  const [busy, setBusy] = useState(false);
  const submit = async (): Promise<void> => {
    if (!file) return;
    setBusy(true);
    const form = new FormData();
    form.append('file', file);
    form.append('message', 'First version');
    try {
      await api(`/workspaces/${workspaceId}/files`, { form });
      toast('ok', `${file.name} added to ${T.main}`);
      refreshBoot();
      onDone();
    } catch (e) {
      toast('error', errorMessage(e));
    } finally {
      setBusy(false);
    }
  };
  return (
    <Modal
      title="Add a file"
      onClose={onClose}
      footer={
        <>
          <button type="button" className="btn" onClick={onClose}>
            Cancel
          </button>
          <button type="button" className="btn primary" disabled={!file || busy} onClick={submit}>
            Add file
          </button>
        </>
      }
    >
      <FileDrop
        accept=".xlsx,.docx"
        acceptsDrop={false}
        onFiles={(files) => setFile(files[0] ?? null)}
      >
        <Upload size={20} />
        <div className="mt-sm">
          {file ? file.name : 'Choose an Excel workbook (.xlsx) or Word document (.docx)'}
        </div>
      </FileDrop>
      <div className="small muted">
        The file becomes version 1 of {T.main}. Later changes go through drafts and change requests.
      </div>
    </Modal>
  );
}
