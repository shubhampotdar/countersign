/**
 * The Conversation tab: impact on the key outputs, the description, what
 * changed, the checks, the timeline with its comment threads, the merge box,
 * and a sidebar with reviewers, the draft, downloads and the rules.
 */
import type { ReactElement } from 'react';
import { Link, useNavigate } from 'react-router-dom';
import {
  ArrowRight,
  CheckCircle2,
  CircleDashed,
  Download,
  FileDiff,
  GitBranch,
  XCircle,
} from 'lucide-react';
import type {
  ChangeRequestPageData,
  CommentThread,
  ReviewerState,
} from '../../../shared/api-types';
import { T } from '../../../shared/glossary';
import { downloadUrl } from '../../api';
import { NewComment } from '../../components/Comments';
import { ImpactPanel, changeLink } from '../../components/Impact';
import { Conversation } from '../../components/Timeline';
import { Avatar, Person, Time } from '../../components/ui';
import { approvalCount, plural } from '../../format';
import { useSession } from '../../session';
import { ChecksCard } from './ChecksCard';
import { isWorkbookCounts } from './counts';
import { MergeBox } from './MergeBox';

type Reload = () => void;

/** Where a thread's anchor is in the Changes view. */
function threadLink(crId: number, thread: CommentThread): string | null {
  const { anchor } = thread;
  if (!anchor) return null;
  const place = anchor.sheet
    ? `sheet=${encodeURIComponent(anchor.sheet)}&r=${anchor.r}&c=${anchor.c}`
    : `block=${anchor.block}`;
  return `/cr/${crId}/changes?${place}`;
}

export function ConversationTab({
  data,
  reload,
  isAuthor,
}: {
  data: ChangeRequestPageData;
  reload: Reload;
  isAuthor: boolean;
}): ReactElement {
  const navigate = useNavigate();
  const { users, me } = useSession();
  const { cr } = data;
  const jump = (thread: CommentThread): void => {
    const to = threadLink(cr.id, thread);
    if (to) navigate(to);
  };
  return (
    <div className="grid-2">
      <div className="col gap-lg" style={{ minWidth: 0 }}>
        <ImpactPanel
          impact={data.impact}
          rule={data.rule}
          title={
            cr.status === 'merged'
              ? 'What this did to the outputs'
              : 'What this does to the outputs'
          }
          linkFor={changeLink(cr.id)}
        />
        <div className="tl-item" style={{ paddingTop: 0 }}>
          <Avatar user={users[cr.author_id]} size="lg" />
          <div className="comment-card grow" style={{ marginTop: 0 }}>
            <div className="ch">
              <Person id={cr.author_id} withAvatar={false} />{' '}
              <span className="muted">
                opened <Time iso={cr.created_at} />
              </span>
            </div>
            <div className="cb">
              {cr.description || <span className="muted">No description provided.</span>}
            </div>
          </div>
        </div>
        <SummaryCard data={data} />
        <ChecksCard data={data} reload={reload} />
        <Conversation
          events={data.timeline}
          threads={data.threads}
          onChanged={reload}
          onJump={jump}
          canWrite
        />
        <MergeBox data={data} reload={reload} />
        {cr.status === 'open' ? (
          <div className="tl-item">
            <Avatar user={me} size="lg" />
            <div className="card grow">
              <div className="card-b">
                <NewComment
                  crId={cr.id}
                  anchor={null}
                  onPosted={reload}
                  placeholder={
                    isAuthor
                      ? 'Add a note for reviewers…'
                      : 'Leave a general comment… (to comment on a specific cell or paragraph, use the Changes tab)'
                  }
                />
              </div>
            </div>
          </div>
        ) : null}
      </div>
      <Sidebar data={data} />
    </div>
  );
}

interface Stat {
  value: number | string;
  label: string;
  swatch: string;
}

/** "+3 / −1": rows and columns inserted and deleted, together. */
function axisChanges(inserted: number, deleted: number): string {
  const added = inserted > 0 ? `+${inserted}` : '0';
  const removed = deleted > 0 ? ` / −${deleted}` : '';
  return `${added}${removed}`;
}

function summaryStats(counts: ChangeRequestPageData['counts']): Stat[] {
  if (isWorkbookCounts(counts)) {
    return [
      { value: counts.input, label: T.input, swatch: 'input' },
      { value: counts.formula, label: T.formula, swatch: 'formula' },
      { value: counts.recalc, label: T.recalc, swatch: 'recalc' },
      {
        value: axisChanges(
          counts.rowsInserted + counts.colsInserted,
          counts.rowsDeleted + counts.colsDeleted,
        ),
        label: 'Rows / columns',
        swatch: 'ins',
      },
    ];
  }
  return [
    { value: counts.modified, label: 'Paragraphs changed', swatch: 'input' },
    { value: counts.inserted, label: 'Paragraphs added', swatch: 'ins' },
    { value: counts.deleted, label: 'Paragraphs removed', swatch: 'del' },
    { value: `+${counts.wordsAdded} / −${counts.wordsRemoved}`, label: 'Words', swatch: 'recalc' },
  ];
}

function SummaryCard({ data }: { data: ChangeRequestPageData }): ReactElement {
  const { cr } = data;
  const mainMovedNote =
    data.merge.mainMoved && cr.status === 'open'
      ? `. ${T.main} is now at version ${data.main.number}.`
      : '.';
  return (
    <div className="card" data-testid="summary-card">
      <div className="card-h">
        <FileDiff size={16} />
        <h3 className="grow">What changed</h3>
        <Link className="btn sm primary" to={`/cr/${cr.id}/changes`}>
          Review changes <ArrowRight size={13} />
        </Link>
      </div>
      <div className="card-b col">
        <div className="bold" data-testid="summary-text">
          {data.summary}
        </div>
        <div className="stat-grid">
          {summaryStats(data.counts).map((stat) => (
            <div key={stat.label} className="stat">
              <div className="n">{stat.value}</div>
              <div className="l">
                <i className={`swatch ${stat.swatch}`} />
                {stat.label}
              </div>
            </div>
          ))}
        </div>
        <div className="small muted">
          Compared with {T.main} version {data.base.number} (the {T.startingPoint} of the draft)
          {mainMovedNote}
        </div>
      </div>
    </div>
  );
}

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

/** Reviewer notes line up under the name, past the avatar. */
const UNDER_NAME = { marginLeft: 26 };
/** Enough of a sha-256 to compare by eye. */
const SHA_PREFIX = 10;

function ReviewerRow({ reviewer }: { reviewer: ReviewerState }): ReactElement {
  const { icon, label } = REVIEWER_STATE[reviewer.state];
  return (
    <div style={{ marginBottom: 10 }} data-testid={`reviewer-state-${reviewer.user_id}`}>
      <div className="row small">
        <Person id={reviewer.user_id} />
        <span className="grow" />
        <span title={label}>{icon}</span>
      </div>
      {reviewer.state === 'approved' ? (
        <div className="tiny muted" style={UNDER_NAME} title={reviewer.version_sha ?? undefined}>
          approved draft v{reviewer.version_number} · sha-256{' '}
          {reviewer.version_sha?.slice(0, SHA_PREFIX)}…
          {reviewer.stale ? ' · out of date: the draft changed since' : ''}
        </div>
      ) : null}
      {reviewer.state === 'dismissed' ? (
        <div className="tiny muted" style={UNDER_NAME}>
          {reviewer.dismissed_reason}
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

function Sidebar({ data }: { data: ChangeRequestPageData }): ReactElement {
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
          <ReviewerRow key={reviewer.user_id} reviewer={reviewer} />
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
          <a href={downloadUrl(data.base.id)}>
            <Download size={12} /> Starting point ({T.main} v{data.base.number})
          </a>
          <a href={downloadUrl(data.head.id)}>
            <Download size={12} /> Latest draft version
          </a>
          {data.mergedVersion ? (
            <a href={downloadUrl(data.mergedVersion.id)}>
              <Download size={12} /> Merged result ({T.main} v{data.mergedVersion.number})
            </a>
          ) : null}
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
