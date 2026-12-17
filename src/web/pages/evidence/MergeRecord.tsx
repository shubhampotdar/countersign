/** How the merge went (writer, self-check, refused attempts) and the audit trail. */
import type { ReactElement } from 'react';
import { mentionsAsText } from '../../components/mentions/MentionText';
import { failureText, SelfCheckProblems } from '../../components/self-check-problems';
import { ShieldAlert, ShieldCheck } from 'lucide-react';
import type { SelfCheck } from '../../../shared/api/engine';
import type { EvidencePack } from '../../../shared/api/evidence';
import type { EventData } from '../../../shared/api/records';
import { absTime } from '../../format';
import { MergeLosses } from '../../components/MergeLosses';
import { TableScroll } from '../../components/TableScroll';
import { who, type MergeFacts } from './parts';

/** What follows the verdict: the note of a copy merge, or what a successful check confirmed. */
function selfCheckDetail(check: SelfCheck | null): string {
  if (check?.note) return `: ${check.note}`;
  if (!check?.ok) return '';
  const { fromDraft, fromMain, decisions } = check.confirmed;
  return `: the merged file was read back and compared with both sides; ${fromDraft} change(s) from the draft and ${fromMain} from Main confirmed, ${decisions} decision(s) applied, no unexplained differences.`;
}

export function MergeDetails({ merge }: { merge: MergeFacts }): ReactElement {
  const verified = merge.selfCheck?.ok ?? false;
  return (
    <>
      <div className={verified ? 'verified' : 'notice'} data-testid="evidence-selfcheck">
        {verified ? <ShieldCheck size={16} /> : <ShieldAlert size={16} />}
        <div>
          <b>{verified ? 'Merge verified' : 'Self-check failed'}</b>
          {selfCheckDetail(merge.selfCheck)}
          {merge.selfCheck && !merge.selfCheck.ok ? (
            <SelfCheckProblems
              residue={merge.selfCheck.residue}
              wayThrough={merge.selfCheck.wayThrough}
            />
          ) : null}
        </div>
      </div>
      <p className="ev-p small">
        Merged {absTime(merge.at)} by {who(merge.by)}; writer: {merge.writer}.
        {merge.notices.length ? ` ${merge.notices.join(' ')}` : ''}
      </p>
      {merge.combineWords === undefined ? null : (
        // the setting decides what the merge combined without asking, so it is part of the record
        <p className="ev-p small" data-testid="evidence-combine-words">
          Edits to different sentences of one paragraph were{' '}
          {merge.combineWords ? 'combined' : 'asked about, not combined'}, as the workspace was set
          when merging.
        </p>
      )}
      <MergeLosses
        lost={merge.lost}
        notCarried={merge.notCarried}
        notCarriedCount={merge.notCarriedCount}
      />
      {merge.refusedAttempts.length > 0 ? (
        <div className="ev-p small warn-text" data-testid="evidence-refused-attempts">
          {merge.refusedAttempts.length} earlier merge attempt(s) were refused by the self-check:
          <ul>
            {merge.refusedAttempts.map((attempt) => (
              <li key={attempt.at}>
                {absTime(attempt.at)} by {who(attempt.by)}:{' '}
                {failureText(attempt.residue, attempt.wayThrough)}
              </li>
            ))}
          </ul>
        </div>
      ) : null}
    </>
  );
}

/** "approved" for `cr.approved`, "review requested" for `cr.review_requested`. */
function eventName(event: string): string {
  return event.replace(/^cr\./, '').replace(/_/g, ' ');
}

/**
 * A comment's words, a quoted excerpt, a version's message, or a refused merge's problems, whichever
 * the event carries.
 */
function eventDetail(data: EventData): string {
  if (data.body) return `: “${mentionsAsText(data.body)}”`;
  if (data.excerpt) return `: “${mentionsAsText(data.excerpt)}”`;
  if (data.message) return `: ${data.message}`;
  // a refused merge: what its self-check found
  if (data.residue?.length)
    return `: ${failureText(data.residue, data.wayThrough, data.residueCount)}`;
  return '';
}

export function AuditTrail({ pack }: { pack: EvidencePack }): ReactElement {
  return (
    <>
      <TableScroll label="Audit trail">
        <table className="ev-table">
          <thead>
            <tr>
              <th>When</th>
              <th>Who</th>
              <th>Event</th>
            </tr>
          </thead>
          <tbody>
            {pack.auditTrail.map((entry, index) => (
              // oxlint-disable-next-line react/no-array-index-key -- events carry no id and can share a time and an actor; the trail is fixed and never reordered
              <tr key={index}>
                <td className="nowrap">{absTime(entry.at)}</td>
                <td>{entry.by?.name ?? 'System'}</td>
                <td>
                  {eventName(entry.event)}
                  {eventDetail(entry.data)}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </TableScroll>
      <p className="ev-p tiny muted">
        {pack.comments.threads} comment thread(s), {pack.comments.resolved} resolved.
      </p>
    </>
  );
}
