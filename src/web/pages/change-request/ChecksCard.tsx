/** The checks run on the latest draft version, each with its findings linked to the place in the changes. */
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

function CheckRow({ crId, check }: { crId: number; check: CheckRun }): ReactElement {
  const [open, setOpen] = useState(false);
  const findings = check.details;
  return (
    <div className="check-row">
      <CheckIcon status={check.status} />
      <div className="grow">
        <div className="row" style={{ gap: 8 }}>
          <b>{check.name}</b>
          {/* neither a pass nor a failure (a check that did not run): said in words */}
          {verdictOf(check.status) === 'other' ? (
            <span className="tag check-other">{statusWords(check.status)}</span>
          ) : null}
          <span className="muted small">{check.summary}</span>
        </div>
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
            {open ? <Findings crId={crId} findings={findings} /> : null}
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
  const tally = tallyChecks(checks);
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
  else if (checks.length > 0) verdict = <span className="tag ok">all passing</span>;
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
          <CheckRow key={check.id} crId={cr.id} check={check} />
        ))}
      </div>
    </div>
  );
}
