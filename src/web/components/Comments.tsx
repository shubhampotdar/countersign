/** Comment threads on a change request: one thread with its replies, and the box to start one. */
import { useState, type ReactElement } from 'react';
import { CheckCircle2, Grid3x3, MessageSquare, Pilcrow, RotateCcw } from 'lucide-react';
import type { Anchor } from '../../engine/browser';
import type { CommentAnchor } from '../../shared/api/engine';
import {
  addComment,
  listReplies,
  resolveComment,
  type CommentThread,
} from '../../shared/api/change-requests';
import { useRest } from '../api/useRest';
import { MoreButton } from './MoreButton';
import { call } from '../api/call';
import { errorMessage } from '../api/client';
import { nameOf, usePeople } from '../people';
import { MentionBox } from './mentions/MentionBox';
import { MentionText } from './mentions/MentionText';
import { useToast } from '../toast';
import { Avatar, Time } from './ui';

/** "Cash Flow!F12" or "Paragraph 14" (blocks are counted from 1 for people). */
function anchorLabel(anchor: Anchor | null): string | null {
  if (!anchor) return null;
  if (anchor.sheet) return `${anchor.sheet}!${anchor.addr ?? ''}`;
  if (anchor.block !== undefined) return `Paragraph ${anchor.block + 1}`;
  return null;
}

function ReplyBox({
  thread,
  compact,
  onChanged,
}: {
  thread: CommentThread;
  compact?: boolean;
  onChanged: () => void;
}): ReactElement {
  const toast = useToast();
  const [reply, setReply] = useState('');
  const [busy, setBusy] = useState(false);
  const send = async (): Promise<void> => {
    if (!reply.trim()) return;
    setBusy(true);
    try {
      await call(addComment, {
        params: { id: thread.crId },
        body: { body: reply, parentId: thread.id },
      });
      setReply('');
      onChanged();
    } catch (e) {
      toast('error', errorMessage(e));
    } finally {
      setBusy(false);
    }
  };
  const setResolved = async (resolved: boolean): Promise<void> => {
    try {
      await call(resolveComment, { params: { id: thread.id }, body: { resolved } });
      onChanged();
    } catch (e) {
      toast('error', errorMessage(e));
    }
  };
  // in a narrow column a one-line box saves room until someone starts typing
  const multiline = !compact || reply !== '';
  return (
    <div className="reply" style={{ flexDirection: 'column', gap: 8 }}>
      {multiline ? (
        <MentionBox
          minHeight={56}
          placeholder="Reply…"
          label="Reply"
          value={reply}
          onChange={setReply}
        />
      ) : (
        <input
          className="input"
          placeholder="Reply…"
          aria-label="Reply"
          value={reply}
          onChange={(e) => setReply(e.target.value)}
        />
      )}
      <div className="row">
        <button type="button" className="btn sm" onClick={() => setResolved(!thread.resolved)}>
          {thread.resolved ? <RotateCcw size={13} /> : <CheckCircle2 size={13} />}{' '}
          {thread.resolved ? 'Reopen' : 'Resolve'}
        </button>
        <span className="grow" />
        <button
          type="button"
          className="btn sm primary"
          disabled={!reply.trim() || busy}
          onClick={send}
        >
          Reply
        </button>
      </div>
    </div>
  );
}

export function ThreadCard({
  t: thread,
  onChanged,
  compact,
  onJump,
  canWrite = true,
}: {
  t: CommentThread;
  onChanged: () => void;
  compact?: boolean;
  onJump?: () => void;
  canWrite?: boolean;
}): ReactElement {
  const personOf = usePeople();
  const replies = useRest(
    listReplies,
    { params: { id: thread.id } },
    { items: thread.replies, nextCursor: thread.repliesNextCursor },
  );
  const label = anchorLabel(thread.anchor);
  const author = personOf(thread.authorId);
  return (
    <div className={`comment-card ${thread.resolved ? 'resolved' : ''}`} data-testid="thread">
      <div className="ch">
        <Avatar user={author} size="sm" />
        <b>{nameOf(author)}</b>
        <span className="muted">
          <Time iso={thread.createdAt} />
        </span>
        <span className="grow" />
        {label ? (
          <button
            type="button"
            className="tag"
            style={{ cursor: onJump ? 'pointer' : 'default' }}
            onClick={onJump}
            title={
              thread.outdated
                ? 'This cell or paragraph no longer exists in the latest version'
                : 'Show in the changes view'
            }
          >
            {thread.anchor?.sheet ? <Grid3x3 size={11} /> : <Pilcrow size={11} />} {label}
          </button>
        ) : null}
        {thread.outdated ? <span className="tag warn">Outdated</span> : null}
        {thread.resolved ? (
          <span className="tag ok">
            <CheckCircle2 size={11} /> Resolved
          </span>
        ) : null}
      </div>
      <div className="cb">
        <MentionText text={thread.body} />
      </div>
      {(replies.items ?? thread.replies).map((r) => (
        <div key={r.id} className="reply">
          <Avatar user={personOf(r.authorId)} size="sm" />
          <div className="grow">
            <div className="small">
              <b>{nameOf(personOf(r.authorId))}</b>{' '}
              <span className="muted">
                <Time iso={r.createdAt} />
              </span>
            </div>
            <div className="body">
              <MentionText text={r.body} />
            </div>
          </div>
        </div>
      ))}
      <MoreButton
        more={replies.more}
        busy={replies.loadingMore}
        error={replies.error}
        label="Show more replies"
      />
      {canWrite ? <ReplyBox thread={thread} compact={compact} onChanged={onChanged} /> : null}
    </div>
  );
}

export function NewComment({
  crId,
  anchor,
  onPosted,
  placeholder = 'Leave a comment…',
}: {
  crId: number;
  /** a cell or a paragraph; null for a general comment */
  anchor: CommentAnchor | null;
  onPosted: () => void;
  placeholder?: string;
}): ReactElement {
  const toast = useToast();
  const [body, setBody] = useState('');
  const [busy, setBusy] = useState(false);
  const post = async (): Promise<void> => {
    setBusy(true);
    try {
      await call(addComment, { params: { id: crId }, body: { body, anchor } });
      setBody('');
      onPosted();
      toast('ok', 'Comment added');
    } catch (e) {
      toast('error', errorMessage(e));
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className="col" style={{ gap: 8 }}>
      <MentionBox
        placeholder={placeholder}
        label="Comment"
        value={body}
        onChange={setBody}
        testId="new-comment"
      />
      <div className="row">
        <span className="grow" />
        <button
          type="button"
          className="btn primary sm"
          disabled={!body.trim() || busy}
          onClick={post}
          data-testid="post-comment"
        >
          <MessageSquare size={13} /> Comment
        </button>
      </div>
    </div>
  );
}
