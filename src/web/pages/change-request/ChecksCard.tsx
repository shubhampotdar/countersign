/**
 * The checks run on the latest draft version, each with its findings linked to the place in the
 * changes. A reported check that does not count for the merge rules (by the author, or not from the
 * account the check is set to) is shown as not counting, with why, and left out of the summary.
 */
import { useState, type ReactElement } from 'react';
import { ExternalLink } from 'lucide-react';
import { Link } from 'react-router-dom';
import {
  CheckCircle2,
  CircleSlash,
  Loader2,
  MinusCircle,
  RefreshCw,
  ShieldCheck,
  XCircle,
} from 'lucide-react';
import {
  rerunChecks,
  type ChangeRequestPageData,
  type CheckRun,
} from '../../../shared/api/change-requests';
import { can } from '../../access';
import { call } from '../../api/call';
import type { CheckFinding } from '../../../shared/api/engine';
import { T } from '../../../shared/glossary';
import { errorMessage } from '../../api/client';
import { plural } from '../../format';
import { nameOf, usePeople } from '../../people';
import { useToast } from '../../toast';
import { statusWords, tallyChecks, verdictOf } from './check-status';
import { NotRecalculatedText, staleCells } from './NotRecalculatedText';

/** Each status has its own shape, and its words for screen readers: never colour alone. */
function CheckIcon({ status }: { status: string }): ReactElement {
  const label = { role: 'img', 'aria-label': statusWords(status) };
  switch (verdictOf(status)) {
    case 'passed':
      return <CheckCircle2 className="check-ic passed" {...label} />;
    case 'failed':
      return <XCircle className="check-ic failed" {...label} />;
    case 'running':
      return <Loader2 className="check-ic running spin" {...label} />;
    case 'neutral':
      return <MinusCircle className="check-ic neutral" {...label} />;
    case 'other':
      return <CircleSlash className="check-ic other" {...label} />;
  }
}

/** Where a finding is in the Changes view, when it names a cell or a paragraph. */
function findingLink(crId: number, finding: CheckFinding): string | null {
  if (finding.sheet) {
    return `/cr/${crId}/changes?sheet=${encodeURIComponent(finding.sheet)}&addr=${finding.addr}`;
  }
  if (finding.block !== undefined) return `/cr/${crId}/changes?block=${finding.block}`;
  return null;
}

/** A check reports each place once, so where and what together name a finding. */
function findingKey(finding: CheckFinding): string {
  return `${finding.location}|${finding.message}`;
}

function Findings({ crId, findings }: { crId: number; findings: CheckFinding[] }): ReactElement {
  return (
    <>
      {findings.map((finding) => {
        const to = findingLink(crId, finding);
        return (
          <div key={findingKey(finding)} className="finding">
            {to ? <Link to={to}>{finding.location}</Link> : finding.location}: {finding.message}
          </div>
        );
      })}
    </>
  );
}

/** Who reported a check through the API: the person or service account whose token it used. */
function ReportedBy({ id }: { id: string | null }): ReactElement {
  const personOf = usePeople();
  return <span>Reported by {id ? nameOf(personOf(id)) : 'another system'}</span>;
}

/** The icon of a report that does not count, named for screen readers as CheckIcon's are. */
const NOT_COUNTED = { role: 'img', 'aria-label': 'Does not count' };

/** Why a report does not count, in words; null when it does. */
function useWhyNotCounted(check: CheckRun, data: ChangeRequestPageData): string | null {
  const personOf = usePeople();
  if (check.counts) return null;
  if (check.reportedBy === data.cr.authorId) return 'Reported by the author of this change request';
  const setTo = data.workspace.requiredCheckReporters[check.name];
  return setTo
    ? `Not from ${nameOf(personOf(setTo))}, the account this check is set to`
    : 'Not from the account this check is set to';
}

function CheckRow({ check, data }: { check: CheckRun; data: ChangeRequestPageData }): ReactElement {
  const [open, setOpen] = useState(false);
  const findings = check.details;
  const notCounted = useWhyNotCounted(check, data);
  return (
    <div className="check-row">
      {notCounted ? (
        // whatever it reported, it is not a pass or a failure here
        <CircleSlash className="check-ic other" {...NOT_COUNTED} />
      ) : (
        <CheckIcon status={check.status} />
      )}
      <div className="grow">
        <div className="row" style={{ gap: 8 }}>
          <b>{check.name}</b>
          {/* neither a pass nor a failure (a check that did not run): said in words */}
          {verdictOf(check.status) === 'other' ? (
            <span className="tag check-other">{statusWords(check.status)}</span>
          ) : null}
          {notCounted ? <span className="tag check-other">Does not count</span> : null}
          <span className="muted small">
            <NotRecalculatedText
              words={check.summary}
              cells={staleCells([check])}
              crId={data.cr.id}
            />
          </span>
        </div>
        {notCounted ? (
          <div className="tiny muted">
            {notCounted}, so its result ({statusWords(check.status)}) does not count toward merging.
          </div>
        ) : null}
        {check.source === 'reported' ? (
          <div className="tiny muted row" style={{ gap: 8 }}>
            {/* reported through the API by another system, on someone's token */}
            <ReportedBy id={check.reportedBy} />
            {check.detailsUrl ? (
              <a href={check.detailsUrl} target="_blank" rel="noopener noreferrer">
                Details <ExternalLink size={11} aria-hidden />
                <span className="sr-only"> (opens in a new tab)</span>
              </a>
            ) : null}
          </div>
        ) : null}
        {findings.length > 0 ? (
          <>
            <button
              type="button"
              className="btn ghost sm"
              style={{ padding: '2px 0' }}
              onClick={() => setOpen((wasOpen) => !wasOpen)}
            >
              {open ? 'Hide' : 'Show'} {plural(findings.length, 'finding')}
            </button>
            {open ? <Findings crId={data.cr.id} findings={findings} /> : null}
          </>
        ) : null}
      </div>
      <span className="tiny muted nowrap">{check.runner}</span>
    </div>
  );
}

export function ChecksCard({
  data,
  reload,
}: {
  data: ChangeRequestPageData;
  reload: () => void;
}): ReactElement {
  const toast = useToast();
  const { checks, cr } = data;
  // the summary is of reports that count, as the server's own counts are
  const counting = checks.filter((check) => check.counts);
  const tally = tallyChecks(counting);
  const rerun = async (): Promise<void> => {
    try {
      await call(rerunChecks, { params: { id: cr.id } });
      reload();
      toast('ok', 'Checks re-run');
    } catch (e) {
      toast('error', errorMessage(e));
    }
  };
  let verdict: ReactElement | null = null;
  if (tally.failed > 0) verdict = <span className="tag bad">{tally.failed} failing</span>;
  else if (tally.unsettled.length > 0)
    verdict = <span className="tag check-other">{tally.unsettled.length} did not run</span>;
  else if (tally.running > 0) verdict = <span className="tag">running</span>;
  else if (counting.length > 0) verdict = <span className="tag ok">all passing</span>;
  return (
    <div className="card" data-testid="checks-card">
      <div className="card-h">
        <ShieldCheck size={16} />
        <h3 className="grow">
          {T.checks}{' '}
          <span className="muted small" style={{ fontWeight: 400 }}>
            on draft version {data.head.number}
          </span>
        </h3>
        {verdict}
        {cr.status === 'open' && can(data.access, 'contribute') ? (
          <button type="button" className="btn sm ghost" onClick={rerun} title="Run again">
            <RefreshCw size={13} />
          </button>
        ) : null}
      </div>
      <div>
        {checks.length === 0 ? <div className="empty small">No checks have run.</div> : null}
        {checks.map((check) => (
          <CheckRow key={check.id} check={check} data={data} />
        ))}
      </div>
    </div>
  );
}
