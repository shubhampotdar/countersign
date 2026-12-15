/** Comment threads on a change request: one thread with its replies, and the box to start one. */
import { useRef, useState, type ReactElement } from 'react';
import { CheckCircle2, Grid3x3, MessageSquare, Pilcrow, RotateCcw } from 'lucide-react';
import type { Anchor } from '../../engine/browser';
import type { CommentAnchor } from '../../shared/api/engine';
import type { User } from '../../shared/api/records';
import {
  addComment,
  listReplies,
  resolveComment,
  type CommentThread,
} from '../../shared/api/change-requests';
import { useRest } from '../api/useRest';
import { MoreButton } from './MoreButton';
import { call } from '../api/call';
import { ApiError, errorMessage } from '../api/client';
import { wayOut, type ConflictPlan } from '../api/conflicts';
import { nameOf, usePeople } from '../people';
import { MentionBox } from './mentions/MentionBox';
import { MentionText, postedWords } from './mentions/MentionText';
import { useToast } from '../toast';
import { usePause } from './usePause';
import { useKeptText } from './useKeptText';
import { KEPT } from '../kept';
import { focusIfLost } from './focus-landing';
import { useRefusedHere } from './useRefusedHere';
import { Avatar, Time } from './ui';
import { NotKeptNote } from './NotKeptNote';
import { BusyButton } from './BusyButton';

/** "Cash Flow!F12" or "Paragraph 14" (blocks are counted from 1 for people). */
function anchorLabel(anchor: Anchor | null): string | null {
  if (!anchor) return null;
  if (anchor.sheet) return `${anchor.sheet}!${anchor.addr ?? ''}`;
  if (anchor.block !== undefined) return `Paragraph ${anchor.block + 1}`;
  return null;
}

/**
 * A comment refused with a 409 (the request closed or merged meanwhile, or anything else): the
 * page loads again, so a request that takes no comments shows no box to type in.
 */
const ON_CONFLICT: ConflictPlan<'load-again'> = {
  head_moved: 'load-again',
  main_moved: 'load-again',
  request_not_open: 'load-again',
  draft_not_active: 'load-again',
  copy_expired: 'load-again',
  merge_blocked: 'load-again',
  unresolved_conflicts: 'load-again',
  self_check_failed: 'load-again',
  already_exists: 'load-again',
  unchanged: 'load-again',
  webhook_inactive: 'load-again',
  changed_since_shown: 'load-again',
  in_progress: 'load-again',
  other: 'load-again',
};

function refusedAsStale(error: unknown): boolean {
  return error instanceof ApiError && wayOut(ON_CONFLICT, error) === 'load-again';
}

/**
 * A comment the server refused for the state of the request (409) is said under its box, where
 * it stays until the text changes; anything else (no connection, too many at once) in a toast.
 */
function sayRefused(
  error: unknown,
  sayHere: (error: ApiError) => void,
  toast: (kind: 'error', text: string) => void,
): void {
  if (error instanceof ApiError && error.status === 409) sayHere(error);
  else toast('error', errorMessage(error));
}

/**
 * After posting, focus goes back into the box, to write the next one or to see what was kept:
 * from the button that was pressed (kept focused while it posted), or from the page if the
 * emptied box disabled it. Focus the person moved elsewhere meanwhile stays where they put it.
 */
function backToTheBox(box: HTMLElement | null): void {
  // a render later: the box is emptied, and the button disabled for that, by then
  setTimeout(() => {
    const field = box?.querySelector<HTMLElement>('textarea, input');
    const focused = document.activeElement;
    if (field && focused instanceof HTMLButtonElement && box?.contains(focused)) field.focus();
    else focusIfLost(field);
  });
}

export function ReplyBox({
  thread,
  compact,
  onChanged,
}: {
  thread: CommentThread;
  compact?: boolean;
  onChanged: () => void;
}): ReactElement {
  const toast = useToast();
  const [reply, setReply] = useKeptText(KEPT.reply(thread.id));
  const box = useRef<HTMLDivElement>(null);
  const [busy, setBusy] = useState(false);
  const pause = usePause('comment');
  const refusedHere = useRefusedHere(reply, 'reply-refused-here');
  const send = async (): Promise<void> => {
    if (!reply.trim()) return;
    refusedHere.clear();
    setBusy(true);
    try {
      const posted = await call(addComment, {
        params: { id: thread.crId },
        body: { body: reply, parentId: thread.id },
      });
      const said = postedWords('Reply added', reply, posted.mentions);
      // a reply shows where it was typed; only a mention nobody got needs saying
      if (said !== 'Reply added') toast('info', said);
      setReply('');
      onChanged();
    } catch (e) {
      pause.notice(e);
      sayRefused(e, refusedHere.say, toast);
      if (refusedAsStale(e)) onChanged();
    } finally {
      setBusy(false);
      backToTheBox(box.current);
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
    <div className="reply" style={{ flexDirection: 'column', gap: 8 }} ref={box}>
      {refusedHere.banner}
      {reply ? <NotKeptNote /> : null}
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
        <BusyButton
          type="button"
          className="btn sm primary"
          busy={busy}
          disabled={!reply.trim() || pause.paused}
          aria-describedby={pause.describedBy}
          onClick={send}
        >
          Reply
        </BusyButton>
      </div>
      {pause.note}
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
  // earlier replies bring the people they name
  const replyAuthor = (id: string): User | undefined => personOf(id) ?? replies.users[id];
  const label = anchorLabel(thread.anchor);
  const author = personOf(thread.authorId);
  return (
    // the address of a notification about it: /cr/5#comment-N
    <div
      id={`comment-${thread.id}`}
      className={`comment-card ${thread.resolved ? 'resolved' : ''}`}
      data-testid="thread"
    >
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
        <div key={r.id} id={`comment-${r.id}`} className="reply">
          <Avatar user={replyAuthor(r.authorId)} size="sm" />
          <div className="grow">
            <div className="small">
              <b>{nameOf(replyAuthor(r.authorId))}</b>{' '}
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
  onChanged,
  placeholder = 'Leave a comment…',
}: {
  crId: number;
  /** a cell or a paragraph; null for a general comment */
  anchor: CommentAnchor | null;
  /** loads the page again: after a comment, or a refusal because the request changed */
  onChanged: () => void;
  placeholder?: string;
}): ReactElement {
  const toast = useToast();
  const [body, setBody] = useKeptText(KEPT.comment(crId, anchor));
  const box = useRef<HTMLDivElement>(null);
  const [busy, setBusy] = useState(false);
  const pause = usePause('comment');
  const refusedHere = useRefusedHere(body, 'comment-refused-here');
  const post = async (): Promise<void> => {
    refusedHere.clear();
    setBusy(true);
    try {
      const posted = await call(addComment, { params: { id: crId }, body: { body, anchor } });
      const said = postedWords('Comment added', body, posted.mentions);
      setBody('');
      onChanged();
      toast(said === 'Comment added' ? 'ok' : 'info', said);
    } catch (e) {
      pause.notice(e);
      sayRefused(e, refusedHere.say, toast);
      if (refusedAsStale(e)) onChanged();
    } finally {
      setBusy(false);
      backToTheBox(box.current);
    }
  };
  return (
    <div className="col" style={{ gap: 8 }} ref={box}>
      {refusedHere.banner}
      {body ? <NotKeptNote /> : null}
      <MentionBox
        placeholder={placeholder}
        label="Comment"
        value={body}
        onChange={setBody}
        testId="new-comment"
      />
      <div className="row">
        <span className="grow" />
        <BusyButton
          type="button"
          className="btn primary sm"
          busy={busy}
          disabled={!body.trim() || pause.paused}
          aria-describedby={pause.describedBy}
          onClick={post}
          data-testid="post-comment"
        >
          <MessageSquare size={13} /> Comment
        </BusyButton>
      </div>
      {pause.note}
    </div>
  );
}
