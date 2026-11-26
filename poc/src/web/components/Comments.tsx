import { useState } from 'react';
import { CheckCircle2, MessageSquare, RotateCcw, Grid3x3, Pilcrow } from 'lucide-react';
import { api } from '../api';
import { Avatar, Time, useSession, useToast } from './ui';

export interface Thread {
  id: number; cr_id: number; author_id: string; body: string; created_at: string;
  anchor: { sheet?: string; r?: number; c?: number; addr?: string; block?: number; excerpt?: string } | null;
  outdated: boolean; resolved: boolean; resolved_by: string | null;
  replies: { id: number; author_id: string; body: string; created_at: string }[];
}

export function anchorLabel(a: Thread['anchor']): string | null {
  if (!a) return null;
  if (a.sheet) return `${a.sheet}!${a.addr ?? ''}`;
  if (a.block !== undefined) return `Paragraph ${a.block + 1}`;
  return null;
}

export function ThreadCard({ t, onChanged, compact, onJump, canWrite = true }: { t: Thread; onChanged: () => void; compact?: boolean; onJump?: () => void; canWrite?: boolean }) {
  const { users } = useSession();
  const toast = useToast();
  const [reply, setReply] = useState('');
  const [busy, setBusy] = useState(false);
  const label = anchorLabel(t.anchor);
  const send = async () => {
    if (!reply.trim()) return;
    setBusy(true);
    try {
      await api(`/change-requests/${t.cr_id}/comments`, { body: { body: reply, parentId: t.id } });
      setReply('');
      onChanged();
    } catch (e) { toast('error', (e as Error).message); } finally { setBusy(false); }
  };
  const resolve = async (resolved: boolean) => {
    try { await api(`/comments/${t.id}/resolve`, { body: { resolved } }); onChanged(); } catch (e) { toast('error', (e as Error).message); }
  };
  return (
    <div className={`comment-card ${t.resolved ? 'resolved' : ''}`} data-testid="thread">
      <div className="ch">
        <Avatar user={users[t.author_id]} size="sm" />
        <b>{users[t.author_id]?.name ?? t.author_id}</b>
        <span className="muted"><Time iso={t.created_at} /></span>
        <span className="grow" />
        {label && (
          <button className="tag" style={{ cursor: onJump ? 'pointer' : 'default' }} onClick={onJump} title={t.outdated ? 'This cell or paragraph no longer exists in the latest version' : 'Show in the changes view'}>
            {t.anchor?.sheet ? <Grid3x3 size={11} /> : <Pilcrow size={11} />} {label}
          </button>
        )}
        {t.outdated && <span className="tag warn">Outdated</span>}
        {t.resolved && <span className="tag ok"><CheckCircle2 size={11} /> Resolved</span>}
      </div>
      <div className="cb">{t.body}</div>
      {t.replies.map((r) => (
        <div key={r.id} className="reply">
          <Avatar user={users[r.author_id]} size="sm" />
          <div className="grow">
            <div className="small"><b>{users[r.author_id]?.name}</b> <span className="muted"><Time iso={r.created_at} /></span></div>
            <div className="body">{r.body}</div>
          </div>
        </div>
      ))}
      {canWrite && (
        <div className="reply" style={{ flexDirection: 'column', gap: 8 }}>
          {!compact || reply ? (
            <textarea className="textarea" style={{ minHeight: 56 }} placeholder="Reply…" value={reply} onChange={(e) => setReply(e.target.value)} />
          ) : (
            <input className="input" placeholder="Reply…" value={reply} onChange={(e) => setReply(e.target.value)} />
          )}
          <div className="row">
            <button className="btn sm" onClick={() => resolve(!t.resolved)}>
              {t.resolved ? <><RotateCcw size={13} /> Reopen</> : <><CheckCircle2 size={13} /> Resolve</>}
            </button>
            <span className="grow" />
            <button className="btn sm primary" disabled={!reply.trim() || busy} onClick={send}>Reply</button>
          </div>
        </div>
      )}
    </div>
  );
}

export function NewComment({ crId, anchor, onPosted, placeholder, autoFocus }: {
  crId: number; anchor: Thread['anchor']; onPosted: () => void; placeholder?: string; autoFocus?: boolean;
}) {
  const toast = useToast();
  const [body, setBody] = useState('');
  const [busy, setBusy] = useState(false);
  const post = async () => {
    setBusy(true);
    try {
      await api(`/change-requests/${crId}/comments`, { body: { body, anchor } });
      setBody('');
      onPosted();
      toast('ok', 'Comment added');
    } catch (e) { toast('error', (e as Error).message); } finally { setBusy(false); }
  };
  return (
    <div className="col" style={{ gap: 8 }}>
      <textarea className="textarea" autoFocus={autoFocus} placeholder={placeholder ?? 'Leave a comment…'} value={body} onChange={(e) => setBody(e.target.value)} data-testid="new-comment" />
      <div className="row"><span className="grow" /><button className="btn primary sm" disabled={!body.trim() || busy} onClick={post} data-testid="post-comment"><MessageSquare size={13} /> Comment</button></div>
    </div>
  );
}
