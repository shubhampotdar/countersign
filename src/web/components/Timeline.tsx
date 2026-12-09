/**
 * The activity log in words: one line per event ("Priya uploaded draft
 * version 3"), and the change-request conversation, where comment events
 * expand into their threads and reviews show their note.
 */
import type { ReactElement, ReactNode } from 'react';
import { Link } from 'react-router-dom';
import {
  BadgeX,
  CheckCircle2,
  CircleDot,
  CircleSlash,
  FileInput,
  FilePlus2,
  Gauge,
  GitBranch,
  GitMerge,
  Lock,
  MessageSquare,
  PencilLine,
  RotateCcw,
  Scale,
  ShieldAlert,
  ShieldCheck,
  Tag,
  Upload,
  UserPlus,
  XCircle,
} from 'lucide-react';
import type {
  ActivityEvent,
  CommentThread,
  EventData,
  MergeWriter,
  ResolvedConflict,
} from '../../shared/api-types';
import { T } from '../../shared/glossary';
import { CUSTOM_CHOICE_PREFIX, conflictPlace, plural } from '../format';
import { ThreadCard } from './Comments';
import { Person, Time } from './ui';

interface EventIcon {
  node: ReactElement;
  /** colour of the icon's circle */
  tone?: 'brand' | 'ok' | 'bad' | 'merged';
}

const ICON_SIZE = 15;

const EVENT_ICONS: Record<string, EventIcon> = {
  'file.added': { node: <FilePlus2 size={ICON_SIZE} />, tone: 'brand' },
  'draft.started': { node: <GitBranch size={ICON_SIZE} /> },
  'draft.closed': { node: <CircleSlash size={ICON_SIZE} /> },
  'cr.opened': { node: <CircleDot size={ICON_SIZE} />, tone: 'ok' },
  'cr.version_added': { node: <Upload size={ICON_SIZE} /> },
  'cr.comment': { node: <MessageSquare size={ICON_SIZE} /> },
  'cr.reply': { node: <MessageSquare size={ICON_SIZE} /> },
  'cr.approved': { node: <CheckCircle2 size={ICON_SIZE} />, tone: 'ok' },
  'cr.changes_requested': { node: <XCircle size={ICON_SIZE} />, tone: 'bad' },
  'cr.approvals_dismissed': { node: <BadgeX size={ICON_SIZE} /> },
  'cr.checks': { node: <ShieldCheck size={ICON_SIZE} /> },
  'cr.merged': { node: <GitMerge size={ICON_SIZE} />, tone: 'merged' },
  'cr.closed': { node: <CircleSlash size={ICON_SIZE} />, tone: 'bad' },
  'cr.reopened': { node: <RotateCcw size={ICON_SIZE} /> },
  'cr.thread_resolved': { node: <CheckCircle2 size={ICON_SIZE} /> },
  'cr.reviewers': { node: <UserPlus size={ICON_SIZE} /> },
  'version.tagged': { node: <Tag size={ICON_SIZE} /> },
  'version.locked': { node: <Lock size={ICON_SIZE} />, tone: 'merged' },
  'cr.merge_verified': { node: <ShieldCheck size={ICON_SIZE} />, tone: 'ok' },
  'cr.merge_check_failed': { node: <ShieldAlert size={ICON_SIZE} />, tone: 'bad' },
  'file.key_output_added': { node: <Gauge size={ICON_SIZE} /> },
  'file.key_output_removed': { node: <Gauge size={ICON_SIZE} /> },
  'workspace.rules_changed': { node: <Scale size={ICON_SIZE} /> },
  'draft.from_copy': { node: <FileInput size={ICON_SIZE} />, tone: 'brand' },
};
const DEFAULT_ICON: EventIcon = { node: <PencilLine size={ICON_SIZE} /> };

function iconFor(type: string): EventIcon {
  return EVENT_ICONS[type] ?? DEFAULT_ICON;
}

/** How the merged file was written, when it was not a plain copy. */
const WRITER_NOTE: Record<MergeWriter, string> = {
  copy: '',
  patch: '. Written by patching Main’s file in place',
  rebuild: '. The file had to be rebuilt',
};

/** "Priya, Marcus" with each name a person chip. */
function PeopleList({ ids }: { ids: string[] }): ReactElement {
  return (
    <>
      {ids.map((id, position) => (
        <span key={id}>
          {position > 0 ? ', ' : null}
          <Person id={id} withAvatar={false} />
        </span>
      ))}
    </>
  );
}

function mergedDetail(data: EventData): ReactNode {
  if (data.conflictsResolved) {
    return <>, deciding {plural(data.conflictsResolved, 'conflict')}</>;
  }
  if (data.mainMoved) return <>, combining it automatically with newer changes on {T.main}</>;
  return null;
}

function MergeVerified({ data }: { data: EventData }): ReactElement {
  const confirmed = data.confirmed ?? { fromMain: 0, fromDraft: 0, decisions: 0 };
  const writerNote = data.writer ? WRITER_NOTE[data.writer] : '';
  return (
    <>
      <b style={{ color: 'var(--ok)' }}>Merge verified</b>:{' '}
      {data.note ?? (
        <>
          the merged file was re-read and compared with both sides;{' '}
          {plural(confirmed.fromDraft, 'change')} from the draft and {confirmed.fromMain} from Main
          are all present
          {confirmed.decisions ? (
            <>, plus {plural(confirmed.decisions, 'recorded decision')}</>
          ) : null}
          , and nothing else differs
        </>
      )}
      {writerNote}
    </>
  );
}

function describe(event: ActivityEvent): ReactNode {
  const data = event.data;
  const who = event.actor_id ? <Person id={event.actor_id} withAvatar={false} /> : <b>System</b>;
  switch (event.type) {
    case 'file.added':
      return (
        <>
          {who} added <b>{data.name}</b> as version 1 of {T.main}
        </>
      );
    case 'draft.started':
      return (
        <>
          {who} started the draft <b>{data.name}</b>
        </>
      );
    case 'draft.closed':
      return (
        <>
          {who} discarded the draft <b>{data.name}</b>
        </>
      );
    case 'cr.opened':
      return (
        <>
          {who} opened this {T.changeRequest.toLowerCase()}
          {data.reviewers?.length ? (
            <>
              {' '}
              and asked <PeopleList ids={data.reviewers} /> to review
            </>
          ) : null}
        </>
      );
    case 'cr.version_added':
      return (
        <>
          {who} {data.source === 'editor' ? 'edited in the browser and saved' : 'uploaded'} draft
          version {data.number}
          {data.message ? (
            <>
              : <i>“{data.message}”</i>
            </>
          ) : null}
        </>
      );
    case 'cr.comment':
      return <>{who} commented</>;
    case 'cr.reply':
      return (
        <>
          {who} replied: <i>“{data.excerpt}”</i>
        </>
      );
    case 'cr.approved':
      return (
        <>
          {who} <b style={{ color: 'var(--ok)' }}>approved</b> these changes
        </>
      );
    case 'cr.changes_requested':
      return (
        <>
          {who} <b style={{ color: 'var(--bad)' }}>requested changes</b>
        </>
      );
    case 'cr.approvals_dismissed':
      return (
        <>
          Approvals from <PeopleList ids={data.users ?? []} /> were dismissed because a new version
          was added
        </>
      );
    case 'cr.checks':
      return (
        <>
          Checks ran on the latest version:{' '}
          <b style={{ color: data.failed ? 'var(--bad)' : 'var(--ok)' }}>
            {data.failed ? `${data.failed} failed` : `all ${data.total} passed`}
          </b>
        </>
      );
    case 'cr.merged':
      return (
        <>
          {who} <b style={{ color: 'var(--merged)' }}>merged</b> this into {T.main} as version{' '}
          {data.number}
          {mergedDetail(data)}
        </>
      );
    case 'cr.closed':
      return <>{who} closed this without merging</>;
    case 'cr.reopened':
      return <>{who} reopened this</>;
    case 'cr.thread_resolved':
      return <>{who} resolved a comment thread</>;
    case 'cr.thread_reopened':
      return <>{who} reopened a comment thread</>;
    case 'cr.reviewers':
      return <>{who} changed the reviewers</>;
    case 'version.tagged':
      return (
        <>
          {who} marked version {data.number} as{' '}
          <span className="tag release">
            <Tag size={10} /> {data.tag}
          </span>
        </>
      );
    case 'version.untagged':
      return (
        <>
          {who} removed the release mark from version {data.number}
        </>
      );
    case 'version.locked':
      return (
        <>
          {who} locked Main version {data.number} as{' '}
          <span className="lock-tag">
            <Lock size={10} /> {data.tag}
          </span>
        </>
      );
    case 'cr.merge_verified':
      return <MergeVerified data={data} />;
    case 'cr.merge_check_failed':
      return (
        <>
          <b style={{ color: 'var(--bad)' }}>Merge refused</b>: the merged file failed its
          self-check, so Main was not changed
          {data.residue?.length ? <>: {data.residue[0]}</> : null}
        </>
      );
    case 'file.key_output_added':
      return (
        <>
          {who} made <b>{data.label}</b> ({data.sheet}!{data.addr}) a key output
        </>
      );
    case 'file.key_output_removed':
      return (
        <>
          {who} removed the key output <b>{data.label}</b>
        </>
      );
    case 'workspace.rules_changed':
      return (
        <>
          {who} changed the merge rules: {data.text}
        </>
      );
    case 'draft.from_copy':
      return (
        <>
          {who} uploaded a returned copy of {data.matchText}; it became the draft <b>{data.name}</b>
        </>
      );
    default:
      return (
        <>
          {who} {event.type}
        </>
      );
  }
}

const RESOLUTION_TEXT: Record<string, string> = {
  main: `kept ${T.main}`,
  branch: 'used the draft',
  base: 'reverted to the starting point',
  keep: 'kept it',
  delete: 'deleted it',
  accept: 'accepted as merged',
  clear: 'cleared',
};

/** A merge decision in words: "kept Main", "typed “4.25%”". */
export function resolutionText(choice: string | undefined): string {
  if (!choice) return 'undecided';
  if (choice.startsWith(CUSTOM_CHOICE_PREFIX))
    return `typed “${choice.slice(CUSTOM_CHOICE_PREFIX.length)}”`;
  return RESOLUTION_TEXT[choice] ?? choice;
}

function ResolutionLine({ resolution }: { resolution: ResolvedConflict }): ReactElement {
  const isDocument = resolution.sheet === 'Document';
  // a paragraph is best named by its label; a cell by its address, with the label after it
  const place = isDocument ? (resolution.label ?? resolution.location) : conflictPlace(resolution);
  const label = resolution.label && !isDocument ? ` (${resolution.label})` : '';
  return (
    <div>
      • {place}
      {label}: {resolutionText(resolution.choice)}
    </div>
  );
}

function EventMeta({ event }: { event: ActivityEvent }): ReactElement {
  return (
    <span className="muted small">
      · <Time iso={event.created_at} />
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
        {showContext && event.cr_id ? (
          <>
            {' '}
            ·{' '}
            <Link to={`/cr/${event.cr_id}`} className="small">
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
          <div className="cb">{body}</div>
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
