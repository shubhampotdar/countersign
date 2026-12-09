/** The change requests of a workspace, open, merged or closed, with their state at a glance. */
import { useState, type ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { CheckCircle2, MessageSquare, XCircle } from 'lucide-react';
import type { ChangeRequestSummary, RequestStatus } from '../../../shared/api-types';
import { KindChips } from '../../components/Kinds';
import { Empty } from '../../components/states';
import { FileIcon, Person, StatusPill, Time } from '../../components/ui';
import { approvalCount } from '../../format';

const REQUEST_FILTERS: readonly RequestStatus[] = ['open', 'merged', 'closed'];
const FILTER_LABEL: Record<RequestStatus, string> = {
  open: 'Open',
  merged: 'Merged',
  closed: 'Closed',
};

export function RequestsTab({ requests }: { requests: ChangeRequestSummary[] }): ReactElement {
  const [filter, setFilter] = useState<RequestStatus>('open');
  const countOf = (status: RequestStatus): number =>
    requests.filter((r) => r.status === status).length;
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
