/** Who approved what, the rules in force, the checks, and each conflict with its decision. */
import type { ReactElement } from 'react';
import type { EvidencePack } from '../../../shared/api/evidence';
import { resolutionText } from '../../components/timeline/resolutions';
import { statusWords, verdictOf } from '../change-request/check-status';
import { absTime } from '../../format';
import { Sha, who, type ChangeRequestFacts } from './parts';
import { TableScroll } from '../../components/TableScroll';
import { conflictTitle } from '../merge/conflict-kinds';

function rulesText(rules: EvidencePack['rules']): string {
  const checks = rules.checksMustPass ? 'must pass' : 'are advisory';
  const approvals = rules.approvalsDismissedOnNewVersion
    ? 'are dismissed when a new version is added'
    : 'are kept across versions';
  const impactRule = rules.impactRule ? `; ${rules.impactRule}` : '';
  const triggered = rules.impactRuleTriggeredBy.length
    ? ` Triggered by: ${rules.impactRuleTriggeredBy.join(', ')}.`
    : '';
  return `Rules in force: ${rules.requiredApprovals} approval(s) required, approvals from anyone who wrote part of the change do not count, checks ${checks}, approvals ${approvals}${impactRule}.${triggered}`;
}

export function Reviews({ pack }: { pack: EvidencePack }): ReactElement {
  return (
    <>
      <TableScroll label="Reviews">
        <table className="ev-table" data-testid="evidence-reviews">
          <thead>
            <tr>
              <th>Reviewer</th>
              <th>Decision</th>
              <th>When</th>
              <th>Version reviewed</th>
              <th>SHA-256 of what was reviewed</th>
            </tr>
          </thead>
          <tbody>
            {pack.reviews.length === 0 ? (
              <tr>
                <td colSpan={5} className="muted">
                  No reviews.
                </td>
              </tr>
            ) : null}
            {pack.reviews.map((review) => (
              <tr
                key={`${review.reviewer?.id ?? ''}|${review.at}`}
                data-testid="evidence-review"
                className={review.dismissed ? 'dim' : ''}
              >
                <td>
                  {who(review.reviewer)}
                  {review.comment ? <div className="tiny muted">“{review.comment}”</div> : null}
                </td>
                <td className="ev-tight">
                  {review.decision}
                  {/* the verdict kept with the merge, not today's */}
                  {review.countedAtMerge === false ? (
                    <div className="tiny warn-text">
                      did not count{review.notCountedReason ? `: ${review.notCountedReason}` : ''}
                    </div>
                  ) : null}
                  {review.dismissed ? (
                    <div className="tiny warn-text">
                      dismissed {review.dismissedAt ? absTime(review.dismissedAt) : ''}:{' '}
                      {review.dismissedReason}
                    </div>
                  ) : null}
                </td>
                <td className="ev-tight">{absTime(review.at)}</td>
                <td>
                  {review.reviewedVersion?.label}
                  {review.matchesFinalDraft ? null : (
                    <div className="tiny warn-text">not the final draft version</div>
                  )}
                </td>
                <td>
                  <Sha hash={review.sha256} />
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </TableScroll>
      <p className="ev-p small muted">{rulesText(pack.rules)}</p>
    </>
  );
}

export function Checks({ checks }: { checks: EvidencePack['checks'] }): ReactElement {
  return (
    <TableScroll label="Checks">
      <table className="ev-table">
        <thead>
          <tr>
            <th>Check</th>
            <th>Result</th>
            <th>Summary</th>
            <th>Ran on</th>
            <th>When</th>
          </tr>
        </thead>
        <tbody>
          {checks.map((check) => (
            <tr key={`${check.key}|${check.startedAt}`}>
              <td>{check.check}</td>
              <td
                className={`ev-tight ${['failed', 'other'].includes(verdictOf(check.result)) ? 'warn-text' : ''}`}
              >
                {statusWords(check.result)}
              </td>
              <td>
                {check.summary}
                {check.findings.length > 0 ? (
                  <ul className="ev-list tiny">
                    {check.findings.map((finding) => (
                      <li key={`${finding.location}|${finding.message}`}>
                        {finding.location}: {finding.message}
                      </li>
                    ))}
                  </ul>
                ) : null}
              </td>
              <td>{check.ranOn?.label}</td>
              <td>{check.completedAt ? absTime(check.completedAt) : 'running'}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </TableScroll>
  );
}

export function Conflicts({
  conflicts,
  status,
}: {
  conflicts: EvidencePack['conflicts'];
  status: ChangeRequestFacts['status'];
}): ReactElement {
  if (conflicts.length === 0) {
    return (
      <p className="ev-p muted">
        {status === 'merged' ? 'No conflicts: nothing needed a decision.' : 'Not merged yet.'}
      </p>
    );
  }
  return (
    <TableScroll label="Conflicts decided">
      <table className="ev-table" data-testid="evidence-conflicts">
        <thead>
          <tr>
            <th>Where</th>
            <th>Problem</th>
            <th>Starting point</th>
            <th>Main</th>
            <th>Draft</th>
            <th>Decision</th>
          </tr>
        </thead>
        <tbody>
          {conflicts.map((conflict) => (
            <tr key={`${conflict.location}|${conflict.problem}`}>
              <td>
                {/* an item's location is its key, which is for the engine; its label names it */}
                {conflict.kind === 'item' ? (conflict.label ?? '') : conflict.location}
                {conflict.label && conflict.kind !== 'item' ? (
                  <div className="tiny muted">{conflict.label}</div>
                ) : null}
              </td>
              <td>
                <b>{conflictTitle(conflict.kind)}</b>
                <div>{conflict.problem}</div>
              </td>
              <td>{conflict.startingPoint}</td>
              <td>{conflict.main}</td>
              <td>{conflict.draft}</td>
              <td>
                <b>{resolutionText(conflict.decision)}</b>
                <div className="tiny muted">by {conflict.decidedBy?.name}</div>
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </TableScroll>
  );
}
