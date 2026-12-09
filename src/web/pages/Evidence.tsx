/** The change-control record for one change request, printable, with a JSON download. */
import type { ReactElement, ReactNode } from 'react';
import { Link, useParams } from 'react-router-dom';
import { ArrowLeft, Download, Printer, ShieldAlert, ShieldCheck } from 'lucide-react';
import type {
  EventData,
  EvidencePack,
  EvidencePerson,
  EvidenceStructuralChange,
  SelfCheck,
} from '../../shared/api-types';
import { useApi } from '../api';
import { resolutionText } from '../components/Timeline';
import { ErrorBox, Loading } from '../components/ui';
import { useCrumbs } from '../crumbs';
import { absTime } from '../format';

type ChangeRequestFacts = EvidencePack['changeRequest'];
type MergeFacts = NonNullable<EvidencePack['merge']>;
type KeyOutputImpact = NonNullable<EvidencePack['keyOutputImpact']>;

function who(person: EvidencePerson | null): string {
  return person ? `${person.name} (${person.title})` : '—';
}

function Sha({ hash }: { hash: string | null | undefined }): ReactElement {
  if (!hash) return <span className="muted">—</span>;
  return (
    <code className="sha" title={hash}>
      {hash}
    </code>
  );
}

function Section({
  number,
  title,
  children,
}: {
  number: number;
  title: string;
  children: ReactNode;
}): ReactElement {
  return (
    <section className="ev-section">
      <h2>
        <span className="ev-n">{number}</span>
        {title}
      </h2>
      {children}
    </section>
  );
}

export function EvidencePage(): ReactElement {
  const { id } = useParams();
  const { data: pack, error } = useApi<EvidencePack>(`/change-requests/${id}/evidence`);
  useCrumbs(
    pack
      ? [
          // the pack names the workspace but does not carry its id
          { label: pack.changeRequest.workspace, to: '/w/1' },
          { label: `Change request #${pack.changeRequest.number}`, to: `/cr/${id}` },
          { label: 'Evidence pack' },
        ]
      : null,
  );
  if (error) {
    return (
      <div className="page">
        <ErrorBox error={error} />
      </div>
    );
  }
  if (!pack) {
    return (
      <div className="page">
        <Loading label="Assembling the record…" />
      </div>
    );
  }
  const cr = pack.changeRequest;
  // sections are numbered in order, and the impact section is there only for workbooks with key outputs
  const sections: { title: string; body: ReactElement }[] = [
    {
      title: 'Stated reason',
      body: (
        <p className="ev-p">
          {cr.reason ?? <span className="muted">No description was given.</span>}
        </p>
      ),
    },
    { title: 'Exact files', body: <ExactFiles hashes={pack.fileHashes} /> },
    { title: 'What changed', body: <WhatChanged changed={pack.whatChanged} /> },
  ];
  if (pack.keyOutputImpact) {
    sections.push({
      title: 'Impact on key outputs',
      body: <OutputImpact impact={pack.keyOutputImpact} />,
    });
  }
  sections.push(
    { title: 'Who authored each version', body: <Versions versions={pack.versions} /> },
    { title: 'Reviews and approvals', body: <Reviews pack={pack} /> },
    { title: 'Checks', body: <Checks checks={pack.checks} /> },
    {
      title: 'Conflicts and decisions',
      body: <Conflicts conflicts={pack.conflicts} status={cr.status} />,
    },
    {
      title: 'Merge and self-check',
      body: pack.merge ? (
        <MergeDetails merge={pack.merge} />
      ) : (
        <p className="ev-p muted">Not merged yet.</p>
      ),
    },
    { title: 'Audit trail', body: <AuditTrail pack={pack} /> },
  );
  return (
    <div className="page" style={{ maxWidth: 1000 }}>
      <div className="row no-print mb">
        <Link to={`/cr/${id}`} className="btn sm">
          <ArrowLeft size={13} /> Back to the change request
        </Link>
        <span className="grow" />
        <a
          className="btn sm"
          href={`/api/change-requests/${id}/evidence?download=1`}
          data-testid="evidence-json"
        >
          <Download size={13} /> Download JSON
        </a>
        <button type="button" className="btn sm primary" onClick={() => window.print()}>
          <Printer size={13} /> Print or save as PDF
        </button>
      </div>
      <div className="card ev" data-testid="evidence">
        <Head pack={pack} cr={cr} />
        {sections.map((section, index) => (
          <Section key={section.title} number={index + 1} title={section.title}>
            {section.body}
          </Section>
        ))}
      </div>
    </div>
  );
}

function Head({ pack, cr }: { pack: EvidencePack; cr: ChangeRequestFacts }): ReactElement {
  return (
    <div className="ev-head">
      <div className="small muted">CHANGE-CONTROL RECORD · {pack.format}</div>
      <h1>
        #{cr.number} {cr.title}
      </h1>
      <div className="ev-meta">
        <span>
          <b>Status:</b> {cr.status}
        </span>
        <span>
          <b>File:</b> {cr.file}
        </span>
        <span>
          <b>Workspace:</b> {cr.workspace}
        </span>
        <span>
          <b>Author:</b> {who(cr.author)}
        </span>
        <span>
          <b>Opened:</b> {absTime(cr.openedAt)}
        </span>
        {cr.mergedAt ? (
          <span>
            <b>Merged:</b> {absTime(cr.mergedAt)} by {who(cr.mergedBy)}
          </span>
        ) : null}
      </div>
      <div className="tiny muted">
        Generated {absTime(pack.generatedAt)} for {who(pack.generatedBy)} by {pack.generator}. File
        fingerprints are SHA-256 of the exact bytes.
      </div>
    </div>
  );
}

function ExactFiles({ hashes }: { hashes: EvidencePack['fileHashes'] }): ReactElement {
  return (
    <table className="ev-table">
      <thead>
        <tr>
          <th>Role</th>
          <th>Version</th>
          <th>SHA-256</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td>Starting point</td>
          <td>{hashes.startingPoint?.label}</td>
          <td>
            <Sha hash={hashes.startingPoint?.sha256} />
          </td>
        </tr>
        <tr>
          <td>Final draft version (what was reviewed)</td>
          <td>{hashes.finalDraftVersion?.label}</td>
          <td>
            <Sha hash={hashes.finalDraftVersion?.sha256} />
          </td>
        </tr>
        {hashes.mainBeforeMerge ? (
          <tr>
            <td>Main just before merging</td>
            <td>{hashes.mainBeforeMerge.label}</td>
            <td>
              <Sha hash={hashes.mainBeforeMerge.sha256} />
            </td>
          </tr>
        ) : null}
        {hashes.mergedMain ? (
          <tr>
            <td>Merged result on Main</td>
            <td>{hashes.mergedMain.label}</td>
            <td>
              <Sha hash={hashes.mergedMain.sha256} />
            </td>
          </tr>
        ) : null}
      </tbody>
    </table>
  );
}

/** "row insert on “Model” at row 14: Total opex". */
function structuralText(change: EvidenceStructuralChange): string {
  const axis = change.kind.startsWith('col') ? 'column' : 'row';
  const at = change.index ? ` at ${axis} ${change.index}` : '';
  const label = change.label ? `: ${change.label}` : '';
  return `${change.kind.replace('-', ' ')} on “${change.sheet}”${at}${label}`;
}

function structuralKey(change: EvidenceStructuralChange): string {
  return `${change.kind}|${change.sheet}|${change.index ?? change.from ?? ''}`;
}

function WhatChanged({ changed }: { changed: EvidencePack['whatChanged'] }): ReactElement {
  const structural = changed.structural ?? [];
  return (
    <>
      <p className="ev-p">
        <b>{changed.summary}</b>
        {changed.recalculatedCells
          ? ` (${changed.recalculatedCells} cells only recalculated and are not listed).`
          : ''}
      </p>
      {structural.length > 0 ? (
        <ul className="ev-list">
          {structural.map((change) => (
            <li key={structuralKey(change)}>{structuralText(change)}</li>
          ))}
        </ul>
      ) : null}
      {changed.cells ? (
        <table className="ev-table" data-testid="evidence-cells">
          <thead>
            <tr>
              <th>Cell</th>
              <th>What</th>
              <th>Before</th>
              <th>After</th>
            </tr>
          </thead>
          <tbody>
            {changed.cells.map((cell) => (
              // a cell is listed once, at its address in the draft
              <tr key={`${cell.sheet}!${cell.cell}`}>
                <td>
                  <div className="mono">
                    {cell.sheet}!{cell.cell}
                  </div>
                  {cell.label ? <div className="tiny muted">{cell.label}</div> : null}
                </td>
                <td>{cell.type}</td>
                <td>
                  {cell.before.value || '(empty)'}
                  {cell.before.formula ? (
                    <div className="mono tiny">{cell.before.formula}</div>
                  ) : null}
                </td>
                <td>
                  {cell.after.value || '(empty)'}
                  {cell.after.formula ? (
                    <div className="mono tiny">{cell.after.formula}</div>
                  ) : null}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      ) : null}
      {changed.paragraphs ? (
        <table className="ev-table">
          <thead>
            <tr>
              <th>Change</th>
              <th>Before</th>
              <th>After</th>
            </tr>
          </thead>
          <tbody>
            {changed.paragraphs.map((paragraph, index) => (
              // oxlint-disable-next-line react/no-array-index-key -- paragraph changes carry no id; the list is fixed and never reordered
              <tr key={index}>
                <td>
                  {paragraph.change}
                  {paragraph.section ? <div className="tiny muted">{paragraph.section}</div> : null}
                </td>
                <td className="serif">{paragraph.before ?? '—'}</td>
                <td className="serif">{paragraph.after ?? '—'}</td>
              </tr>
            ))}
          </tbody>
        </table>
      ) : null}
    </>
  );
}

function OutputImpact({ impact }: { impact: KeyOutputImpact }): ReactElement {
  return (
    <>
      <p className="ev-p small muted">
        {impact.comparison}
        {impact.note ? `. ${impact.note}` : ''}
      </p>
      <table className="ev-table">
        <thead>
          <tr>
            <th>Output</th>
            <th>Cell</th>
            <th className="num">Before</th>
            <th className="num">After</th>
            <th className="num">Change</th>
          </tr>
        </thead>
        <tbody>
          {impact.outputs.map((output) => (
            <tr key={output.output}>
              <td>{output.output}</td>
              <td className="mono">{output.cell}</td>
              <td className="num">{output.before}</td>
              <td className="num">{output.after}</td>
              <td className="num">
                <b>{output.change}</b>
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </>
  );
}

function Versions({ versions }: { versions: EvidencePack['versions'] }): ReactElement {
  return (
    <table className="ev-table">
      <thead>
        <tr>
          <th>Version</th>
          <th>Author</th>
          <th>When</th>
          <th>How / note</th>
          <th>SHA-256</th>
        </tr>
      </thead>
      <tbody>
        {versions.map((version) => (
          <tr key={version.version}>
            <td>Draft v{version.version}</td>
            <td>{who(version.author)}</td>
            <td>{absTime(version.at)}</td>
            <td>
              {version.how}: {version.message}
            </td>
            <td>
              <Sha hash={version.sha256} />
            </td>
          </tr>
        ))}
      </tbody>
    </table>
  );
}

function rulesText(rules: EvidencePack['rules']): string {
  const checks = rules.checksMustPass ? 'must pass' : 'are advisory';
  const approvals = rules.approvalsDismissedOnNewVersion
    ? 'are dismissed when a new version is added'
    : 'are kept across versions';
  const impactRule = rules.impactRule ? `; ${rules.impactRule}` : '';
  const triggered = rules.impactRuleTriggeredBy.length
    ? ` Triggered by: ${rules.impactRuleTriggeredBy.join(', ')}.`
    : '';
  return `Rules in force: ${rules.requiredApprovals} approval(s) required, authors cannot approve their own request, checks ${checks}, approvals ${approvals}${impactRule}.${triggered}`;
}

function Reviews({ pack }: { pack: EvidencePack }): ReactElement {
  return (
    <>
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
              className={review.dismissed ? 'dim' : ''}
            >
              <td>
                {who(review.reviewer)}
                {review.comment ? <div className="tiny muted">“{review.comment}”</div> : null}
              </td>
              <td className="ev-tight">
                {review.decision}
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
      <p className="ev-p small muted">{rulesText(pack.rules)}</p>
    </>
  );
}

function Checks({ checks }: { checks: EvidencePack['checks'] }): ReactElement {
  return (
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
            <td className={`ev-tight ${check.result === 'failed' ? 'warn-text' : ''}`}>
              {check.result}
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
  );
}

function Conflicts({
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
              {conflict.location}
              {conflict.label ? <div className="tiny muted">{conflict.label}</div> : null}
            </td>
            <td>{conflict.problem}</td>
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
  );
}

/** What follows the verdict: the note of a copy merge, or what a successful check confirmed. */
function selfCheckDetail(check: SelfCheck | null): string {
  if (check?.note) return `: ${check.note}`;
  if (!check?.ok) return '';
  const { fromDraft, fromMain, decisions } = check.confirmed;
  return `: the merged file was read back and compared with both sides; ${fromDraft} change(s) from the draft and ${fromMain} from Main confirmed, ${decisions} decision(s) applied, no unexplained differences.`;
}

function MergeDetails({ merge }: { merge: MergeFacts }): ReactElement {
  const verified = merge.selfCheck?.ok ?? false;
  return (
    <>
      <div className={verified ? 'verified' : 'notice'} data-testid="evidence-selfcheck">
        {verified ? <ShieldCheck size={16} /> : <ShieldAlert size={16} />}
        <div>
          <b>{verified ? 'Merge verified' : 'Self-check failed'}</b>
          {selfCheckDetail(merge.selfCheck)}
        </div>
      </div>
      <p className="ev-p small">
        Merged {absTime(merge.at)} by {who(merge.by)}; writer: {merge.writer}.
        {merge.notices.length ? ` ${merge.notices.join(' ')}` : ''}
      </p>
      {merge.refusedAttempts.length > 0 ? (
        <p className="ev-p small warn-text">
          {merge.refusedAttempts.length} earlier merge attempt(s) were refused by the self-check.
        </p>
      ) : null}
    </>
  );
}

/** "approved" for `cr.approved`, "review requested" for `cr.review_requested`. */
function eventName(event: string): string {
  return event.replace(/^cr\./, '').replace(/_/g, ' ');
}

/** A comment's words, a quoted excerpt, or a version's message, whichever the event carries. */
function eventDetail(data: EventData): string {
  if (data.body) return `: “${data.body}”`;
  if (data.excerpt) return `: “${data.excerpt}”`;
  if (data.message) return `: ${data.message}`;
  return '';
}

function AuditTrail({ pack }: { pack: EvidencePack }): ReactElement {
  return (
    <>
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
      <p className="ev-p tiny muted">
        {pack.comments.threads} comment thread(s), {pack.comments.resolved} resolved.
      </p>
    </>
  );
}
