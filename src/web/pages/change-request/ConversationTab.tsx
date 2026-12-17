/**
 * The Conversation tab: impact on the key outputs, the description, what
 * changed, the checks, the timeline with its comment threads, the merge box,
 * and a sidebar with reviewers, the draft, downloads and the rules.
 */
import { useRef, type ReactElement } from 'react';
import { useConversationFocus } from './useConversationFocus';
import { useNavigate } from 'react-router-dom';
import type { ChangeRequestPageData, CommentThread } from '../../../shared/api/change-requests';
import type { ActivityEvent } from '../../../shared/api/records';
import type { Rest } from '../../api/useRest';
import { MoreButton } from '../../components/MoreButton';
import { can } from '../../access';
import { NewComment } from '../../components/Comments';
import { ImpactPanel, changeLink } from '../../components/Impact';
import { Conversation } from '../../components/timeline/Timeline';
import { Avatar, Person, Time } from '../../components/ui';
import { useSession } from '../../session';
import { usePeople } from '../../people';
import { ChecksCard } from './ChecksCard';
import { MergeBox } from './merge-box/MergeBox';
import { Sidebar } from './Sidebar';
import { SummaryCard } from './SummaryCard';

/** Where a thread's anchor is in the Changes view. */
function threadLink(crId: number, thread: CommentThread): string | null {
  const { anchor } = thread;
  if (!anchor) return null;
  const place = anchor.sheet
    ? `sheet=${encodeURIComponent(anchor.sheet)}&r=${anchor.r}&c=${anchor.c}`
    : `block=${anchor.block}`;
  return `/cr/${crId}/changes?${place}`;
}

/** Oldest first: the page's newest events, with earlier pages loaded after them, back in order. */
function inTimeOrder(events: readonly ActivityEvent[]): ActivityEvent[] {
  return events.toSorted((a, b) => a.createdAt.localeCompare(b.createdAt) || a.id - b.id);
}

export function ConversationTab({
  data,
  reload,
  askAgain,
  isAuthor,
  timeline,
  threads,
  focusOn = null,
}: {
  data: ChangeRequestPageData;
  reload: () => void;
  /** load the page again, asking the server to try work that stopped now */
  askAgain: () => void;
  isAuthor: boolean;
  /** the timeline and the threads loaded so far, and the way to the rest */
  timeline: Rest<ActivityEvent>;
  threads: Rest<CommentThread>;
  /** a newer version asked for with "Show it": its summary takes the focus once shown */
  focusOn?: number | null;
}): ReactElement {
  const navigate = useNavigate();
  const { me } = useSession();
  const personOf = usePeople();
  const { cr } = data;
  // a comment in the timeline is shown with its thread, so earlier events come with earlier threads
  const earlier =
    timeline.more || threads.more
      ? (): void => {
          timeline.more?.();
          threads.more?.();
        }
      : null;
  const conversation = useRef<HTMLDivElement>(null);
  const busy = timeline.loadingMore || threads.loadingMore;
  const showEarlier = useConversationFocus({ conversation, earlier, busy });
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
          <Avatar user={personOf(cr.authorId)} size="lg" />
          <div className="comment-card grow" style={{ marginTop: 0 }}>
            <div className="ch">
              <Person id={cr.authorId} withAvatar={false} />{' '}
              <span className="muted">
                opened <Time iso={cr.createdAt} />
              </span>
            </div>
            <div className="cb">
              {cr.description || <span className="muted">No description provided.</span>}
            </div>
          </div>
        </div>
        <SummaryCard data={data} focusOn={focusOn} />
        <ChecksCard data={data} reload={reload} />
        <MoreButton
          more={showEarlier}
          busy={busy}
          error={timeline.error ?? threads.error}
          label="Show earlier activity"
        />
        <div ref={conversation}>
          <Conversation
            events={inTimeOrder(timeline.items ?? data.timeline)}
            threads={threads.items ?? data.threads}
            status={cr.status}
            onChanged={reload}
            onJump={jump}
            canWrite={can(data.access, 'comment')}
          />
        </div>
        <MergeBox data={data} reload={reload} askAgain={askAgain} />
        {cr.status === 'open' && can(data.access, 'comment') ? (
          <div className="tl-item">
            <Avatar user={me} size="lg" />
            <div className="card grow">
              <div className="card-b">
                <NewComment
                  crId={cr.id}
                  anchor={null}
                  onChanged={reload}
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
