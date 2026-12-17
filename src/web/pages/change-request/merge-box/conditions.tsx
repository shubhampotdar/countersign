/** The conditions listed in the merge box: reviews, checks, the impact rule, and Main moving on. */
import type { ReactElement, ReactNode } from 'react';
import { AlertTriangle, Check, Clock, XCircle } from 'lucide-react';
import type { ChangeRequestPageData, ImpactRule } from '../../../../shared/api/change-requests';
import type { Refusal } from '../../../../shared/api/records';
import { T } from '../../../../shared/glossary';
import { Person } from '../../../components/ui';
import { approvalCount, plural } from '../../../format';
import { statusWords, tallyChecks } from '../check-status';
import {
  NotRecalculatedText,
  notRecalculatedCheck,
  saysNotRecalculated,
  staleCells,
} from '../NotRecalculatedText';

/** One condition of the merge box: a coloured icon, a headline and a line of detail. */
export function Condition({
  tone,
  icon,
  title,
  detail,
  testId,
}: {
  tone: 'ok' | 'warn' | 'bad';
  icon: ReactElement;
  title: ReactNode;
  detail: ReactNode;
  testId?: string;
}): ReactElement {
  return (
    <div className="mb-row" data-testid={testId}>
      <span className={`mb-ic ${tone}`}>{icon}</span>
      <div className="grow">
        {title}
        <div className="small muted mt-sm">{detail}</div>
      </div>
    </div>
  );
}

export function ReviewCondition({ data }: { data: ChangeRequestPageData }): ReactElement {
  const approvalsOk = data.approvals >= data.required;
  const requesters = data.reviewers.filter((r) => r.state === 'changes_requested');
  if (requesters.length) {
    return (
      <Condition
        tone="bad"
        icon={<AlertTriangle size={16} />}
        title={<b>Changes requested</b>}
        detail={
          <>
            {requesters.map((r) => (
              <Person key={r.userId} id={r.userId} withAvatar={false} />
            ))}{' '}
            asked for changes.
          </>
        }
      />
    );
  }
  return (
    <Condition
      tone={approvalsOk ? 'ok' : 'warn'}
      icon={approvalsOk ? <Check size={16} /> : <AlertTriangle size={16} />}
      title={<b>{approvalsOk ? 'Approved' : 'Review required'}</b>}
      detail={
        // the server words what is missing, including that writers of the change do not count
        approvalsOk
          ? `${approvalCount(data.approvals, data.required)}.`
          : (data.blockers.find(saysApprovalsMissing) ??
            `${approvalCount(data.approvals, data.required)}.`)
      }
    />
  );
}

/** the server's blocker for approvals still needed, e.g. "Needs 1 more approval from …" */
function saysApprovalsMissing(blocker: string): boolean {
  return /^Needs \d+ more approvals? /.test(blocker);
}

const CHECKS_RULE = 'Checks must pass before merging (workspace rule).';

/** Only checks that all passed (or gave no verdict) let the merge through; anything else says why. */
export function ChecksCondition({ data }: { data: ChangeRequestPageData }): ReactElement {
  // a report that does not count for the rules (by the author, or not from the account set) is left out
  const counting = data.checks.filter((check) => check.counts);
  const tally = tallyChecks(counting);
  const checksOk = counting.length > 0 && tally.allPassing;
  let title: string;
  let detail: ReactNode = CHECKS_RULE;
  if (checksOk) title = 'All checks passed';
  else if (tally.failed > 0) title = `${plural(tally.failed, 'check')} failing`;
  else if (tally.unsettled.length > 0) {
    // a check that did not run has not passed: its own reason is what to act on. Those held up by
    // formulas not recalculated share one reason, which the server words once for all of them
    const stale = data.blockers.find(saysNotRecalculated);
    const others = stale
      ? tally.unsettled.filter((check) => !notRecalculatedCheck(check))
      : tally.unsettled;
    title = `${plural(tally.unsettled.length, 'check')} did not run`;
    detail = (
      <>
        {stale ? (
          <div data-testid="not-recalculated-blocker">
            <NotRecalculatedText words={stale} cells={staleCells(counting)} crId={data.cr.id} />
          </div>
        ) : null}
        {others.map((check) => (
          <div key={check.id}>
            {check.name}:{' '}
            <NotRecalculatedText
              words={check.summary}
              cells={staleCells([check])}
              crId={data.cr.id}
            />
          </div>
        ))}
        {CHECKS_RULE}
      </>
    );
  } else if (tally.running > 0) title = 'Checks are running';
  else title = 'No checks have run';
  return (
    <Condition
      tone={checksOk ? 'ok' : 'bad'}
      icon={checksOk ? <Check size={16} /> : <XCircle size={16} />}
      title={<b>{title}</b>}
      detail={detail}
    />
  );
}

/**
 * Checks the workspace requires by name that have not passed on the version under review: they
 * keep the merge waiting, whether they failed, are still running or were never reported.
 */
export function ExpectedChecksCondition({
  data,
}: {
  data: ChangeRequestPageData;
}): ReactElement | null {
  const { expectedChecks } = data;
  if (expectedChecks.length === 0) return null;
  const stateOf = (name: string): string => {
    const run = data.checks.find((check) => check.name === name);
    return run ? statusWords(run.status) : 'not reported yet on this version';
  };
  return (
    <Condition
      testId="expected-checks"
      tone="warn"
      icon={<Clock size={16} />}
      title={<b>Waiting for {plural(expectedChecks.length, 'required check')}</b>}
      detail={
        <>
          {expectedChecks.map((name) => (
            <div key={name}>
              {name}: {stateOf(name)}
            </div>
          ))}
          The workspace requires these to pass on the version under review.
        </>
      }
    />
  );
}

export function RuleCondition({ rule }: { rule: ImpactRule }): ReactElement {
  const moves = rule.triggered.map((t) => `${t.label} ${t.deltaText}`).join(', ');
  return (
    <Condition
      testId="rule-row"
      tone={rule.satisfied ? 'ok' : 'warn'}
      icon={rule.satisfied ? <Check size={16} /> : <AlertTriangle size={16} />}
      title={
        <b>
          {rule.satisfied
            ? `Signed off by ${rule.approverName}`
            : `Needs sign-off from ${rule.approverName}`}
        </b>
      }
      detail={
        <>
          {moves}. Workspace rule: a move of more than {rule.bps} bps in a key output needs approval
          from {rule.approverName}
          {rule.approverTitle ? ` (${rule.approverTitle})` : ''}, checked again on the final merged
          numbers.
        </>
      }
    />
  );
}

/**
 * A document merge after Main moved may combine paragraphs both sides changed, and which ones only
 * the merge page's preview says: it is merged from there, never here first and warned after.
 */
export function mergedFromMergePage(data: Pick<ChangeRequestPageData, 'file' | 'merge'>): boolean {
  return data.file.kind === 'docx' && data.merge.mainMoved && data.merge.conflicts === 0;
}

/** Whether Main moved under the draft, and what that means for merging. */
export function mainStatus(
  merge: ChangeRequestPageData['merge'],
  combinesParagraphs = false,
): {
  title: string;
  detail: string;
} {
  const newer = plural(merge.mainVersionsSince, 'newer version');
  if (merge.conflicts) {
    return {
      title: `${plural(merge.conflicts, 'conflict')} with ${T.main} ${merge.conflicts === 1 ? 'needs' : 'need'} a decision`,
      detail: `${T.main} changed some of the same cells or paragraphs after this draft started (${newer}). Everything else will be combined automatically.`,
    };
  }
  if (merge.mainMoved && combinesParagraphs) {
    return {
      title: `No conflicts with ${T.main}`,
      detail: `${T.main} has ${newer}. Paragraphs both sides changed may be combined: look at the merge, and read them through, before merging.`,
    };
  }
  if (merge.mainMoved) {
    return {
      title: `No conflicts with ${T.main}`,
      detail: `${T.main} has ${newer}; both sets of changes will be combined automatically.`,
    };
  }
  return {
    title: `${T.main} has not changed since this draft started`,
    detail: 'The draft will become the new version of Main as it is.',
  };
}

const CANNOT_TITLE: Record<Refusal['kind'], string> = {
  too_large: 'Too large to merge at once',
  unreadable: 'A file could not be read to merge it',
  not_checked: 'The merge could not be worked out this time',
  timed_out: 'Working out the merge ran out of time',
};

/** Work that stopped, or ran out of time, may finish if asked again; the others are refused the same. */
export function mayAskAgain(refusal: Refusal): boolean {
  return refusal.kind === 'not_checked' || refusal.kind === 'timed_out';
}

/**
 * The merge of this request cannot be worked out: why, in the server's words, which say what to
 * do instead. Work that stopped may finish if asked again; the others would be refused the same.
 */
export function MergeCannot({
  refusal,
  onAskAgain,
}: {
  refusal: Refusal;
  onAskAgain: () => void;
}): ReactElement {
  return (
    <Condition
      testId="merge-refusal"
      tone="bad"
      icon={<AlertTriangle size={16} />}
      title={<b>{CANNOT_TITLE[refusal.kind]}</b>}
      detail={
        <>
          {refusal.message}
          {mayAskAgain(refusal) ? (
            <>
              {' '}
              <button
                type="button"
                className="btn sm"
                onClick={onAskAgain}
                data-testid="merge-ask-again"
              >
                Ask again
              </button>
            </>
          ) : null}
        </>
      }
    />
  );
}
