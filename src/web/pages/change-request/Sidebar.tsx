/** The sidebar of a change request: reviewers and their state, the draft, downloads and the rules. */
import type { ReactElement } from 'react';
import { Link } from 'react-router-dom';
import {
  CheckCircle2,
  CircleAlert,
  CircleDashed,
  Download,
  GitBranch,
  XCircle,
} from 'lucide-react';
import type { ChangeRequestPageData, ReviewerState } from '../../../shared/api/change-requests';
import { T } from '../../../shared/glossary';
import { Person } from '../../components/ui';
import { VersionDownload } from '../../components/DownloadButton';
import { approvalCount, plural } from '../../format';

const REVIEWER_STATE: Record<ReviewerState['state'], { icon: ReactElement; label: string }> = {
  approved: { icon: <CheckCircle2 size={16} color="var(--ok)" />, label: 'Approved' },
  changes_requested: {
    icon: <XCircle size={16} color="var(--bad)" />,
    label: 'Requested changes',
  },
  dismissed: {
    icon: <CircleDashed size={16} color="var(--muted)" />,
    label: 'Approval dismissed (new version)',
  },
  pending: { icon: <CircleDashed size={16} color="#d4a72c" />, label: 'Waiting for review' },
};
/** an approval the merge does not count: never the plain approved mark */
const NOT_COUNTED = {
  icon: <CircleAlert size={16} color="var(--muted)" />,
  label: 'Approval does not count',
};

/** Reviewer notes line up under the name, past the avatar. */
const UNDER_NAME = { marginLeft: 26 };
/** Enough of a sha-256 to compare by eye. */
const SHA_PREFIX = 10;

function ReviewerRow({ reviewer }: { reviewer: ReviewerState }): ReactElement {
  const notCounted = reviewer.state === 'approved' && !reviewer.counts;
  const { icon, label } = notCounted ? NOT_COUNTED : REVIEWER_STATE[reviewer.state];
  return (
    <div style={{ marginBottom: 10 }} data-testid={`reviewer-state-${reviewer.userId}`}>
      <div className="row small">
        <Person id={reviewer.userId} />
        <span className="grow" />
        {notCounted ? (
          <span className="tiny muted row" style={{ gap: 4 }}>
            {icon}
            {label}
          </span>
        ) : (
          <span title={label}>
            {icon}
            <span className="sr-only">{label}</span>
          </span>
        )}
      </div>
      {reviewer.state === 'approved' ? (
        <div className="tiny muted" style={UNDER_NAME} title={reviewer.versionSha ?? undefined}>
          approved draft v{reviewer.versionNumber} · sha-256{' '}
          {reviewer.versionSha?.slice(0, SHA_PREFIX)}…
          {reviewer.stale && !notCounted ? ' · out of date: the draft changed since' : ''}
        </div>
      ) : null}
      {notCounted && reviewer.notCountedReason ? (
        <div className="tiny warn-text" style={UNDER_NAME}>
          {reviewer.notCountedReason}
        </div>
      ) : null}
      {reviewer.state === 'dismissed' ? (
        <div className="tiny muted" style={UNDER_NAME}>
          {reviewer.dismissedReason}
        </div>
      ) : null}
      {reviewer.requiredByRule ? (
        <div className="tiny warn-text" style={UNDER_NAME}>
          required by the impact rule
        </div>
      ) : null}
    </div>
  );
}

export function Sidebar({ data }: { data: ChangeRequestPageData }): ReactElement {
  return (
    <div>
      <div className="sidebar-section">
        <h4>
          Reviewers{' '}
          <span className="tiny" data-testid="approval-count">
            {approvalCount(data.approvals, data.required)}
          </span>
        </h4>
        {data.reviewers.length === 0 ? <div className="small muted">No reviewers yet</div> : null}
        {data.reviewers.map((reviewer) => (
          <ReviewerRow key={reviewer.userId} reviewer={reviewer} />
        ))}
      </div>
      <div className="sidebar-section">
        <h4>Draft</h4>
        <div className="small col" style={{ gap: 6 }}>
          <Link to={`/d/${data.draft.id}`}>
            <GitBranch size={12} /> {data.draft.name}
          </Link>
          <span className="muted">
            Started from {T.main} version {data.base.number}
          </span>
          <span className="muted">Latest: draft version {data.head.number}</span>
        </div>
      </div>
      <div className="sidebar-section">
        <h4>Downloads</h4>
        <div className="col small" style={{ gap: 6 }}>
          <VersionDownload
            version={data.base}
            fileName={data.file.name}
            className="link-btn"
            icon={<Download size={12} />}
            words={`Starting point (${T.main} v${data.base.number})`}
          />
          <VersionDownload
            version={data.head}
            fileName={data.file.name}
            className="link-btn"
            icon={<Download size={12} />}
            words="Latest draft version"
          />
          {data.mergedVersion ? (
            <VersionDownload
              version={data.mergedVersion}
              fileName={data.file.name}
              className="link-btn"
              icon={<Download size={12} />}
              words={`Merged result (${T.main} v${data.mergedVersion.number})`}
            />
          ) : null}
        </div>
      </div>
      <div className="sidebar-section">
        <h4>Rules</h4>
        <div className="small muted col" style={{ gap: 4 }}>
          <span>{plural(data.required, 'approval')} required</span>
          <span>{data.requireChecks ? 'Checks must pass' : 'Checks are advisory'}</span>
          <span>Approvals from anyone who wrote part of the change do not count</span>
        </div>
      </div>
    </div>
  );
}
