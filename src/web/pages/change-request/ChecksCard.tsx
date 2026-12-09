/** The checks run on the latest draft version, each with its findings linked to the place in the changes. */
import { useState, type ReactElement } from 'react';
import { Link } from 'react-router-dom';
import { CheckCircle2, Loader2, MinusCircle, RefreshCw, ShieldCheck, XCircle } from 'lucide-react';
import type { ChangeRequestPageData, CheckRun } from '../../../shared/api/change-requests';
// the contract's engine group, by its namespace: a direct path to it reads as the engine itself
import type { engine } from '../../../shared/api';
import { T } from '../../../shared/glossary';
import { errorMessage, request } from '../../api/client';
import { plural } from '../../format';
import { useToast } from '../../toast';

function CheckIcon({ status }: { status: CheckRun['status'] }): ReactElement {
  if (status === 'passed') return <CheckCircle2 className="check-ic passed" />;
  if (status === 'failed') return <XCircle className="check-ic failed" />;
  if (status === 'running') return <Loader2 className="check-ic running spin" />;
  return <MinusCircle className="check-ic neutral" />;
}

/** Where a finding is in the Changes view, when it names a cell or a paragraph. */
function findingLink(crId: number, finding: engine.CheckFinding): string | null {
  if (finding.sheet) {
    return `/cr/${crId}/changes?sheet=${encodeURIComponent(finding.sheet)}&addr=${finding.addr}`;
  }
  if (finding.block !== undefined) return `/cr/${crId}/changes?block=${finding.block}`;
  return null;
}

/** A check reports each place once, so where and what together name a finding. */
function findingKey(finding: engine.CheckFinding): string {
  return `${finding.location}|${finding.message}`;
}

function Findings({
  crId,
  findings,
}: {
  crId: number;
  findings: engine.CheckFinding[];
}): ReactElement {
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

function CheckRow({ crId, check }: { crId: number; check: CheckRun }): ReactElement {
  const [open, setOpen] = useState(false);
  const findings = check.details;
  return (
    <div className="check-row">
      <CheckIcon status={check.status} />
      <div className="grow">
        <div className="row" style={{ gap: 8 }}>
          <b>{check.name}</b>
          <span className="muted small">{check.summary}</span>
        </div>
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
  const failed = checks.filter((c) => c.status === 'failed').length;
  const rerun = async (): Promise<void> => {
    try {
      await request(`/change-requests/${cr.id}/rerun-checks`, { body: {} });
      reload();
      toast('ok', 'Checks re-run');
    } catch (e) {
      toast('error', errorMessage(e));
    }
  };
  let verdict: ReactElement | null = null;
  if (checks.length > 0) {
    verdict = failed ? (
      <span className="tag bad">{failed} failing</span>
    ) : (
      <span className="tag ok">all passing</span>
    );
  }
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
        {cr.status === 'open' ? (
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
