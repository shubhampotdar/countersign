/** What happened in an event, said in a line: "Priya uploaded draft version 3". */
import type { ReactElement, ReactNode } from 'react';
import { Lock, Tag } from 'lucide-react';
import type { ActivityEvent, EventData, MergeWriter } from '../../../shared/api/records';
import { T } from '../../../shared/glossary';
import { plural } from '../../format';
import { colLetters } from '../sheet-grid/addresses';
import { mentionsAsText } from '../mentions/MentionText';
import { failureText } from '../self-check-problems';
import { choicesText } from './resolutions';
import { statusWords } from '../../pages/change-request/check-status';
import { Person } from '../ui';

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

/** "all 3 passed", or what kept them from all passing: "1 failed, 2 did not run". */
function ChecksOutcome({ data }: { data: EventData }): ReactElement {
  const failed = data.failed ?? 0;
  const notRun = data.notRun ?? 0;
  if (!failed && !notRun) {
    return <b style={{ color: 'var(--ok)' }}>all {data.total} passed</b>;
  }
  const parts = [failed ? `${failed} failed` : '', notRun ? `${notRun} did not run` : ''];
  return (
    <b style={{ color: failed ? 'var(--bad)' : 'var(--warn)' }}>
      {parts.filter(Boolean).join(', ')}
    </b>
  );
}

function mergedDetail(data: EventData): ReactNode {
  if (data.conflictsResolved) {
    const each = choicesText(data.choices ?? {});
    return (
      <>
        , deciding {plural(data.conflictsResolved, 'conflict')}
        {each ? ` (${each})` : ''}
      </>
    );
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

/** A column of a sheet, as the person knows it from the sheet's own letters. */
const columnText = (column: number): string => `column ${colLetters(column)}`;

/**
 * A sheet's key column chosen, changed or cleared. Said to be saved, not used: comparisons match
 * rows by what they hold until the engine matches by a column, and then say so themselves.
 */
function rowKeyText(data: EventData): ReactNode {
  const had =
    data.previousColumn === null || data.previousColumn === undefined
      ? null
      : columnText(data.previousColumn);
  if (data.column === null || data.column === undefined) {
    return (
      <>
        cleared {had ? `${had}, ` : 'the column '}saved as the column to match the rows of{' '}
        <b>{data.sheet}</b> by
      </>
    );
  }
  return (
    <>
      saved {columnText(data.column)} as the column to match the rows of <b>{data.sheet}</b> by
      {had ? `, in place of ${had}` : ''}
    </>
  );
}

/**
 * Why approvals were dismissed, as the server gave it ("The file’s row key was changed after
 * approval."), to follow "were dismissed: ". An event saved before reasons were given was always
 * a new version: the only cause then.
 */
function dismissedBecause(reason: string | undefined): string {
  const said = (reason ?? 'A new version was added after approval.').trim().replace(/\.$/, '');
  return said.charAt(0).toLowerCase() + said.slice(1);
}

/** What is known about an event only from the events around it. */
export interface EventContext {
  /** a version added while its change request was closed: nobody reviewed or checked it then */
  whileClosed?: boolean;
}

export function describe(event: ActivityEvent, context: EventContext = {}): ReactNode {
  const data = event.data;
  const who = event.actorId ? <Person id={event.actorId} withAvatar={false} /> : <b>System</b>;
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
          {context.whileClosed ? ' while this was closed' : null}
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
          {who} replied: <i>“{mentionsAsText(data.excerpt ?? '')}”</i>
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
          Approvals from <PeopleList ids={data.users ?? []} /> were dismissed:{' '}
          {dismissedBecause(data.reason)}
          {event.actorId ? (
            <>
              , by <Person id={event.actorId} withAvatar={false} />
            </>
          ) : null}
          .
        </>
      );
    case 'cr.checks':
      return (
        <>
          Checks ran on the latest version: <ChecksOutcome data={data} />
        </>
      );
    case 'cr.check_reported':
      // reported through the API: by the person or service account whose token it used
      return (
        <>
          {event.actorId ? who : 'Another system'} reported {data.name}:{' '}
          {statusWords(data.status ?? '').toLowerCase()}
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
      // closed by the server itself (an upgrade keeping one open request per draft): its reason
      return !event.actorId && data.note ? (
        <>{data.note}</>
      ) : (
        <>{who} closed this without merging</>
      );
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
          {data.residue?.length ? (
            <>: {failureText(data.residue, data.wayThrough, data.residueCount)}</>
          ) : null}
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
    case 'file.row_key':
      return (
        <>
          {who} {rowKeyText(data)}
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
