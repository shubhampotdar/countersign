/** The change requests of a workspace, open, merged or closed, with their state at a glance. */
import type { ReactElement } from 'react';
import { Link, useSearchParams } from 'react-router-dom';
import { CheckCircle2, CircleSlash, MessageSquare, XCircle } from 'lucide-react';
import type { RequestStatus } from '../../../shared/api/records';
import type { ChangeRequestSummary, WorkspacePageData } from '../../../shared/api/workspaces';
import { KindChips } from '../../components/Kinds';
import { Empty } from '../../components/states';
import { FileIcon, Person, StatusPill, Time } from '../../components/ui';
import { approvalCount, plural } from '../../format';

const REQUEST_FILTERS: readonly RequestStatus[] = ['open', 'merged', 'closed'];
const FILTER_LABEL: Record<RequestStatus, string> = {
  open: 'Open',
  merged: 'Merged',
  closed: 'Closed',
};

/** The filter named in the address (`?status=merged`), so it survives leaving the tab, reloads and links. */
function useStatusFilter(): [RequestStatus, (status: RequestStatus) => void] {
  const [params, setParams] = useSearchParams();
  const named = params.get('status');
  const filter = REQUEST_FILTERS.find((status) => status === named) ?? 'open';
  const setFilter = (status: RequestStatus): void =>
    setParams(
      (was) => {
        const next = new URLSearchParams(was);
        if (status === 'open') next.delete('status');
        else next.set('status', status);
        return next;
      },
      // choosing a filter is not a place to come back to with Back
      { replace: true },
    );
  return [filter, setFilter];
}

export function RequestsTab({
  requests,
  totals,
}: {
  /** the requests loaded so far: a long list comes a page at a time */
  requests: ChangeRequestSummary[];
  /** the whole counts, from the server */
  totals: Pick<WorkspacePageData['totals'], 'openRequests' | 'mergedRequests' | 'closedRequests'>;
}): ReactElement {
  const [filter, setFilter] = useStatusFilter();
  const countOf = (status: RequestStatus): number =>
    ({ open: totals.openRequests, merged: totals.mergedRequests, closed: totals.closedRequests })[
      status
    ];
  const shown = requests.filter((r) => r.status === filter);
  return (
    <div className="card">
      <div className="card-h">
        {REQUEST_FILTERS.map((status) => (
          <button
            type="button"
            key={status}
            className={`btn sm ${filter === status ? 'primary' : 'ghost'}`}
            aria-pressed={filter === status}
            onClick={() => setFilter(status)}
          >
            {FILTER_LABEL[status]} ({countOf(status)})
          </button>
        ))}
      </div>
      <div className="list">
        {shown.length === 0 ? <Empty>Nothing here.</Empty> : null}
        {shown.map((request) => (
          <RequestRow key={request.id} request={request} />
        ))}
      </div>
    </div>
  );
}

/** The checks' state in words beside its icon: a hover title reaches neither screen readers nor touch. */
function ChecksStatus({ checks }: { checks: ChangeRequestSummary['checks'] }): ReactElement | null {
  if (checks.total === 0) return null;
  let icon = <CheckCircle2 size={15} color="var(--ok)" aria-hidden />;
  let words = 'Checks passing';
  if (checks.failed) {
    icon = <XCircle size={15} color="var(--bad)" aria-hidden />;
    words = 'Checks failing';
  } else if (checks.notRun) {
    // a check that could not run has not passed, and blocks the merge like a failure
    icon = <CircleSlash size={15} color="var(--warn)" aria-hidden />;
    words = `${plural(checks.notRun, 'check')} did not run`;
  }
  return (
    <span className="row tiny muted" style={{ gap: 4 }}>
      {icon}
      <span>{words}</span>
    </span>
  );
}

/** One change request in a list; a search across workspaces also names its workspace. */
export function RequestRow({
  request,
  workspaceName,
}: {
  request: ChangeRequestSummary;
  workspaceName?: string;
}): ReactElement {
  const counts = request.diff.counts;
  return (
    <div className="list-item" data-testid="request-row">
      <StatusPill status={request.status} />
      <div className="grow" style={{ minWidth: 0 }}>
        <Link to={`/cr/${request.id}`} className="bold" style={{ color: 'var(--text)' }}>
          {request.title}
        </Link>
        <div className="small muted mt-sm row" style={{ gap: 6, flexWrap: 'wrap' }}>
          {workspaceName ? <span>{workspaceName} ·</span> : null}
          <span>#{request.number}</span>·<FileIcon kind={request.file.kind} small />
          <span>{request.file.name}</span>·
          <span>
            opened <Time iso={request.createdAt} /> by{' '}
            <Person id={request.authorId} withAvatar={false} />
          </span>
        </div>
        {counts ? (
          <div className="mt-sm">
            <KindChips kind={request.file.kind} counts={counts} compact testId="row-kinds" />
          </div>
        ) : null}
        {/* why there are no counts (it could not be compared, not that nothing changed), or that
            those shown are from before the comparison changed (`earlier`) */}
        {request.diff.refusal ? (
          <div className="small muted mt-sm" data-testid="row-refused">
            {request.diff.refusal.message}
          </div>
        ) : null}
      </div>
      <div className="row small muted" style={{ gap: 12 }}>
        <ChecksStatus checks={request.checks} />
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
