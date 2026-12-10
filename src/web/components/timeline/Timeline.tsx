/**
 * The activity log in words: one line per event ("Priya uploaded draft
 * version 3"), and the change-request conversation, where comment events
 * expand into their threads and reviews show their note.
 */
import type { ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { MessageSquare } from 'lucide-react';
import type { CommentThread } from '../../../shared/api/change-requests';
import type { ActivityEvent } from '../../../shared/api/records';
import { ThreadCard } from '../Comments';
import { Time } from '../ui';
import { describe } from './describe';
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
}: {
  e: ActivityEvent;
  showContext?: boolean;
}): ReactElement {
  const icon = iconFor(event.type);
  const resolutions = event.type === 'cr.merged' ? (event.data.resolutions ?? []) : [];
  return (
    <div className="tl-item">
      <span className={`tl-icon ${icon.tone ?? ''}`}>{icon.node}</span>
      <div className="tl-body">
        {describe(event)} <EventMeta event={event} />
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
export function Conversation({
  events,
  threads,
  onChanged,
  onJump,
  canWrite,
}: {
  events: ActivityEvent[];
  threads: CommentThread[];
  onChanged: () => void;
  onJump: (thread: CommentThread) => void;
  canWrite: boolean;
}): ReactElement {
  const threadsById = new Map(threads.map((t) => [t.id, t]));
  // replies are shown inside their thread, so their own events would repeat them
  const shown = events.filter((e) => e.type !== 'cr.reply');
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
        return <EventLine key={event.id} e={event} />;
      })}
    </div>
  );
}
