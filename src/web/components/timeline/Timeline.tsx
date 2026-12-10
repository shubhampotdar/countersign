/**
 * The activity log in words: one line per event ("Priya uploaded draft
 * version 3"), and the change-request conversation, where comment events
 * expand into their threads and reviews show their note.
 */
import type { ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { MessageSquare } from 'lucide-react';
import type { CommentThread } from '../../../shared/api/change-requests';
import type { ActivityEvent, RequestStatus } from '../../../shared/api/records';
import { ThreadCard } from '../Comments';
import { Time } from '../ui';
import { describe, type EventContext } from './describe';
import { ICON_SIZE, iconFor } from './icons';
import { ResolutionLine } from './resolutions';
import { MentionText } from '../mentions/MentionText';

function EventMeta({ event }: { event: ActivityEvent }): ReactElement {
  return (
    <span className="muted small">
      · <Time iso={event.createdAt} />
    </span>
  );
}

export function EventLine({
  e: event,
  showContext,
  context,
}: {
  e: ActivityEvent;
  showContext?: boolean;
  context?: EventContext;
}): ReactElement {
  const icon = iconFor(event.type);
  const resolutions = event.type === 'cr.merged' ? (event.data.resolutions ?? []) : [];
  return (
    <div className="tl-item">
      <span className={`tl-icon ${icon.tone ?? ''}`}>{icon.node}</span>
      <div className="tl-body">
        {describe(event, context)} <EventMeta event={event} />
        {showContext && event.crId ? (
          <>
            {' '}
            ·{' '}
            <Link to={`/cr/${event.crId}`} className="small">
              view request
            </Link>
          </>
        ) : null}
        {resolutions.length > 0 ? (
          <div className="small muted mt-sm">
            {resolutions.map((r) => (
              <ResolutionLine key={r.id} resolution={r} />
            ))}
          </div>
        ) : null}
      </div>
    </div>
  );
}

/** A review with a note reads as the event line followed by the note in a card. */
function ReviewWithNote({ event, body }: { event: ActivityEvent; body: string }): ReactElement {
  const icon = iconFor(event.type);
  return (
    <div className="tl-item">
      <span className={`tl-icon ${icon.tone}`}>{icon.node}</span>
      <div className="tl-body">
        {describe(event)} <EventMeta event={event} />
        <div className="comment-card">
          <div className="cb">
            <MentionText text={body} />
          </div>
        </div>
      </div>
    </div>
  );
}

function isReview(event: ActivityEvent): boolean {
  return event.type === 'cr.approved' || event.type === 'cr.changes_requested';
}

/** Conversation: events interleaved with full comment threads and review notes. */
/**
 * The versions added while the request was closed. Loaded events always run up to the newest, so
 * walking back from the status now is exact even when the close is on a page not yet loaded.
 */
export function addedWhileClosed(
  events: readonly ActivityEvent[],
  status: RequestStatus,
): Set<number> {
  const found = new Set<number>();
  let after: RequestStatus = status;
  for (const event of events.toReversed()) {
    if (event.type === 'cr.version_added' && after === 'closed') found.add(event.id);
    if (event.type === 'cr.closed') after = 'open';
    if (event.type === 'cr.reopened') after = 'closed';
  }
  return found;
}

export function Conversation({
  events,
  threads,
  status,
  onChanged,
  onJump,
  canWrite,
}: {
  events: ActivityEvent[];
  threads: CommentThread[];
  /** the request's status now */
  status: RequestStatus;
  onChanged: () => void;
  onJump: (thread: CommentThread) => void;
  canWrite: boolean;
}): ReactElement {
  const threadsById = new Map(threads.map((t) => [t.id, t]));
  // replies are shown inside their thread, so their own events would repeat them
  const shown = events.filter((e) => e.type !== 'cr.reply');
  const whileClosed = addedWhileClosed(events, status);
  return (
    <div className="timeline">
      {shown.map((event) => {
        if (event.type === 'cr.comment') {
          const { commentId } = event.data;
          const thread = commentId === undefined ? undefined : threadsById.get(commentId);
          if (!thread) return null;
          return (
            <div key={event.id} className="tl-item">
              <span className="tl-icon">
                <MessageSquare size={ICON_SIZE} />
              </span>
              <div className="tl-body">
                <ThreadCard
                  t={thread}
                  onChanged={onChanged}
                  onJump={thread.anchor ? () => onJump(thread) : undefined}
                  canWrite={canWrite}
                />
              </div>
            </div>
          );
        }
        if (isReview(event) && event.data.body) {
          return <ReviewWithNote key={event.id} event={event} body={event.data.body} />;
        }
        return (
          <EventLine
            key={event.id}
            e={event}
            context={{ whileClosed: whileClosed.has(event.id) }}
          />
        );
      })}
    </div>
  );
}
