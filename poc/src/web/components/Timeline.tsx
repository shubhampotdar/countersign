import type { ReactNode } from 'react';
import { Link } from 'react-router-dom';
import {
  CheckCircle2, CircleDot, CircleSlash, FilePlus2, GitBranch, GitMerge, MessageSquare, RotateCcw, Tag, Upload, XCircle,
  ShieldCheck, UserPlus, PencilLine, BadgeX, ShieldAlert, Gauge, Lock, Scale, FileInput,
} from 'lucide-react';
import { T } from '../../shared/glossary';
import { Person, Time } from './ui';
import { ThreadCard, type Thread } from './Comments';

export interface Ev { id: number; type: string; actor_id: string | null; data: any; created_at: string; cr_id?: number; file_id?: number }

function icon(type: string): { node: ReactNode; cls?: string } {
  switch (type) {
    case 'file.added': return { node: <FilePlus2 size={15} />, cls: 'brand' };
    case 'draft.started': return { node: <GitBranch size={15} /> };
    case 'draft.closed': return { node: <CircleSlash size={15} /> };
    case 'cr.opened': return { node: <CircleDot size={15} />, cls: 'ok' };
    case 'cr.version_added': return { node: <Upload size={15} /> };
    case 'cr.comment': case 'cr.reply': return { node: <MessageSquare size={15} /> };
    case 'cr.approved': return { node: <CheckCircle2 size={15} />, cls: 'ok' };
    case 'cr.changes_requested': return { node: <XCircle size={15} />, cls: 'bad' };
    case 'cr.approvals_dismissed': return { node: <BadgeX size={15} /> };
    case 'cr.checks': return { node: <ShieldCheck size={15} /> };
    case 'cr.merged': return { node: <GitMerge size={15} />, cls: 'merged' };
    case 'cr.closed': return { node: <CircleSlash size={15} />, cls: 'bad' };
    case 'cr.reopened': return { node: <RotateCcw size={15} /> };
    case 'cr.thread_resolved': return { node: <CheckCircle2 size={15} /> };
    case 'cr.reviewers': return { node: <UserPlus size={15} /> };
    case 'version.tagged': return { node: <Tag size={15} /> };
    case 'version.locked': return { node: <Lock size={15} />, cls: 'merged' };
    case 'cr.merge_verified': return { node: <ShieldCheck size={15} />, cls: 'ok' };
    case 'cr.merge_check_failed': return { node: <ShieldAlert size={15} />, cls: 'bad' };
    case 'file.key_output_added': case 'file.key_output_removed': return { node: <Gauge size={15} /> };
    case 'workspace.rules_changed': return { node: <Scale size={15} /> };
    case 'draft.from_copy': return { node: <FileInput size={15} />, cls: 'brand' };
    default: return { node: <PencilLine size={15} /> };
  }
}

function describe(e: Ev): ReactNode {
  const d = e.data ?? {};
  const who = e.actor_id ? <Person id={e.actor_id} withAvatar={false} /> : <b>{'System'}</b>;
  switch (e.type) {
    case 'file.added': return <>{who} added <b>{d.name}</b> as version 1 of {T.main}</>;
    case 'draft.started': return <>{who} started the draft <b>{d.name}</b></>;
    case 'draft.closed': return <>{who} discarded the draft <b>{d.name}</b></>;
    case 'cr.opened': return <>{who} opened this {T.changeRequest.toLowerCase()}{d.reviewers?.length ? <> and asked {d.reviewers.map((r: string, i: number) => <span key={r}>{i > 0 && ', '}<Person id={r} withAvatar={false} /></span>)} to review</> : null}</>;
    case 'cr.version_added': return <>{who} {d.source === 'editor' ? 'edited in the browser and saved' : 'uploaded'} draft version {d.number}{d.message ? <>: <i>“{d.message}”</i></> : null}</>;
    case 'cr.comment': return <>{who} commented</>;
    case 'cr.reply': return <>{who} replied: <i>“{d.excerpt}”</i></>;
    case 'cr.approved': return <>{who} <b style={{ color: 'var(--ok)' }}>approved</b> these changes</>;
    case 'cr.changes_requested': return <>{who} <b style={{ color: 'var(--bad)' }}>requested changes</b></>;
    case 'cr.approvals_dismissed': return <>Approvals from {d.users.map((u: string, i: number) => <span key={u}>{i > 0 && ', '}<Person id={u} withAvatar={false} /></span>)} were dismissed because a new version was added</>;
    case 'cr.checks': return <>Checks ran on the latest version: <b style={{ color: d.failed ? 'var(--bad)' : 'var(--ok)' }}>{d.failed ? `${d.failed} failed` : `all ${d.total} passed`}</b></>;
    case 'cr.merged': return <>{who} <b style={{ color: 'var(--merged)' }}>merged</b> this into {T.main} as version {d.number}{d.conflictsResolved ? <>, deciding {d.conflictsResolved} conflict{d.conflictsResolved === 1 ? '' : 's'}</> : d.mainMoved ? <>, combining it automatically with newer changes on {T.main}</> : null}</>;
    case 'cr.closed': return <>{who} closed this without merging</>;
    case 'cr.reopened': return <>{who} reopened this</>;
    case 'cr.thread_resolved': return <>{who} resolved a comment thread</>;
    case 'cr.thread_reopened': return <>{who} reopened a comment thread</>;
    case 'cr.reviewers': return <>{who} changed the reviewers</>;
    case 'version.tagged': return <>{who} marked version {d.number} as <span className="tag release"><Tag size={10} /> {d.tag}</span></>;
    case 'version.untagged': return <>{who} removed the release mark from version {d.number}</>;
    case 'version.locked': return <>{who} locked Main version {d.number} as <span className="lock-tag"><Lock size={10} /> {d.tag}</span></>;
    case 'cr.merge_verified': {
      const c = d.confirmed ?? {};
      return <><b style={{ color: 'var(--ok)' }}>Merge verified</b>: {d.note ?? <>the merged file was re-read and compared with both sides; {c.fromDraft} change{c.fromDraft === 1 ? '' : 's'} from the draft and {c.fromMain} from Main are all present{c.decisions ? <>, plus {c.decisions} recorded decision{c.decisions === 1 ? '' : 's'}</> : null}, and nothing else differs</>}{d.writer === 'patch' ? '. Written by patching Main’s file in place' : d.writer === 'rebuild' ? '. The file had to be rebuilt' : ''}</>;
    }
    case 'cr.merge_check_failed': return <><b style={{ color: 'var(--bad)' }}>Merge refused</b>: the merged file failed its self-check, so Main was not changed{d.residue?.length ? <>: {d.residue[0]}</> : null}</>;
    case 'file.key_output_added': return <>{who} made <b>{d.label}</b> ({d.sheet}!{d.addr}) a key output</>;
    case 'file.key_output_removed': return <>{who} removed the key output <b>{d.label}</b></>;
    case 'workspace.rules_changed': return <>{who} changed the merge rules: {d.text}</>;
    case 'draft.from_copy': return <>{who} uploaded a returned copy of {d.matchText}; it became the draft <b>{d.name}</b></>;
    default: return <>{who} {e.type}</>;
  }
}

export function EventLine({ e, showContext }: { e: Ev; showContext?: boolean }) {
  const ic = icon(e.type);
  return (
    <div className="tl-item">
      <span className={`tl-icon ${ic.cls ?? ''}`}>{ic.node}</span>
      <div className="tl-body">
        {describe(e)} <span className="muted small">· <Time iso={e.created_at} /></span>
        {showContext && e.cr_id && <> · <Link to={`/cr/${e.cr_id}`} className="small">view request</Link></>}
        {e.type === 'cr.merged' && e.data.resolutions?.length > 0 && (
          <div className="small muted mt-sm">
            {e.data.resolutions.map((r: any) => (
              <div key={r.id}>• {r.sheet === 'Document' ? r.label ?? r.location : /^[A-Z]+\d+$/.test(r.location) ? `${r.sheet}!${r.location}` : `${r.sheet} · ${r.location}`}{r.label && r.sheet !== 'Document' ? ` (${r.label})` : ''}: {resolutionText(r.choice)}</div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}

export function resolutionText(choice: string | undefined) {
  if (!choice) return 'undecided';
  if (choice === 'main') return `kept ${T.main}`;
  if (choice === 'branch') return 'used the draft';
  if (choice === 'base') return 'reverted to the starting point';
  if (choice === 'keep') return 'kept it';
  if (choice === 'delete') return 'deleted it';
  if (choice === 'accept') return 'accepted as merged';
  if (choice === 'clear') return 'cleared';
  if (choice.startsWith('custom:')) return `typed “${choice.slice(7)}”`;
  return choice;
}

/** Conversation: events interleaved with full comment threads and review notes. */
export function Conversation({ events, threads, onChanged, onJump, canWrite }: {
  events: Ev[]; threads: Thread[]; onChanged: () => void; onJump: (t: Thread) => void; canWrite: boolean;
}) {
  const byId = new Map(threads.map((t) => [t.id, t]));
  return (
    <div className="timeline">
      {events.filter((e) => e.type !== 'cr.reply').map((e) => {
        if (e.type === 'cr.comment') {
          const t = byId.get(e.data.commentId);
          if (!t) return null;
          return (
            <div key={e.id} className="tl-item">
              <span className="tl-icon"><MessageSquare size={15} /></span>
              <div className="tl-body">
                <ThreadCard t={t} onChanged={onChanged} onJump={t.anchor ? () => onJump(t) : undefined} canWrite={canWrite} />
              </div>
            </div>
          );
        }
        if ((e.type === 'cr.approved' || e.type === 'cr.changes_requested') && e.data.body) {
          const ic = icon(e.type);
          return (
            <div key={e.id} className="tl-item">
              <span className={`tl-icon ${ic.cls}`}>{ic.node}</span>
              <div className="tl-body">
                {describe(e)} <span className="muted small">· <Time iso={e.created_at} /></span>
                <div className="comment-card"><div className="cb">{e.data.body}</div></div>
              </div>
            </div>
          );
        }
        return <EventLine key={e.id} e={e} />;
      })}
    </div>
  );
}
