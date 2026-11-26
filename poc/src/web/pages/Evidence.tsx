import type { ReactNode } from 'react';
import { Link, useParams } from 'react-router-dom';
import { ArrowLeft, Download, Printer, ShieldCheck, ShieldAlert } from 'lucide-react';
import { useApi } from '../api';
import { useCrumbs } from '../App';
import { ErrorBox, Loading, absTime } from '../components/ui';
import { resolutionText } from '../components/Timeline';

const who = (u: any) => (u ? `${u.name} (${u.title})` : '—');
const Sha = ({ h }: { h?: string | null }) => (h ? <code className="sha" title={h}>{h}</code> : <span className="muted">—</span>);

function Section({ n, title, children }: { n: number; title: string; children: ReactNode }) {
  return (
    <section className="ev-section">
      <h2><span className="ev-n">{n}</span>{title}</h2>
      {children}
    </section>
  );
}

/** The change-control record for one change request, printable, with a JSON download. */
export function EvidencePage() {
  const { id } = useParams();
  const { data: ev, error } = useApi<any>(`/change-requests/${id}/evidence`);
  useCrumbs(ev ? [{ label: ev.changeRequest.workspace, to: '/w/1' }, { label: `Change request #${ev.changeRequest.number}`, to: `/cr/${id}` }, { label: 'Evidence pack' }] : null);
  if (error) return <div className="page"><ErrorBox error={error} /></div>;
  if (!ev) return <div className="page"><Loading label="Assembling the record…" /></div>;
  const c = ev.changeRequest;
  const h = ev.fileHashes;
  let n = 0;
  return (
    <div className="page" style={{ maxWidth: 1000 }}>
      <div className="row no-print mb">
        <Link to={`/cr/${id}`} className="btn sm"><ArrowLeft size={13} /> Back to the change request</Link>
        <span className="grow" />
        <a className="btn sm" href={`/api/change-requests/${id}/evidence?download=1`} data-testid="evidence-json"><Download size={13} /> Download JSON</a>
        <button className="btn sm primary" onClick={() => window.print()}><Printer size={13} /> Print or save as PDF</button>
      </div>
      <div className="card ev" data-testid="evidence">
        <div className="ev-head">
          <div className="small muted">CHANGE-CONTROL RECORD · {ev.format}</div>
          <h1>#{c.number} {c.title}</h1>
          <div className="ev-meta">
            <span><b>Status:</b> {c.status}</span>
            <span><b>File:</b> {c.file}</span>
            <span><b>Workspace:</b> {c.workspace}</span>
            <span><b>Author:</b> {who(c.author)}</span>
            <span><b>Opened:</b> {absTime(c.openedAt)}</span>
            {c.mergedAt && <span><b>Merged:</b> {absTime(c.mergedAt)} by {who(c.mergedBy)}</span>}
          </div>
          <div className="tiny muted">Generated {absTime(ev.generatedAt)} for {who(ev.generatedBy)} by {ev.generator}. File fingerprints are SHA-256 of the exact bytes.</div>
        </div>

        <Section n={++n} title="Stated reason">
          <p className="ev-p">{c.reason ?? <span className="muted">No description was given.</span>}</p>
        </Section>

        <Section n={++n} title="Exact files">
          <table className="ev-table">
            <thead><tr><th>Role</th><th>Version</th><th>SHA-256</th></tr></thead>
            <tbody>
              <tr><td>Starting point</td><td>{h.startingPoint?.label}</td><td><Sha h={h.startingPoint?.sha256} /></td></tr>
              <tr><td>Final draft version (what was reviewed)</td><td>{h.finalDraftVersion?.label}</td><td><Sha h={h.finalDraftVersion?.sha256} /></td></tr>
              {h.mainBeforeMerge && <tr><td>Main just before merging</td><td>{h.mainBeforeMerge.label}</td><td><Sha h={h.mainBeforeMerge.sha256} /></td></tr>}
              {h.mergedMain && <tr><td>Merged result on Main</td><td>{h.mergedMain.label}</td><td><Sha h={h.mergedMain.sha256} /></td></tr>}
            </tbody>
          </table>
        </Section>

        <Section n={++n} title="What changed">
          <p className="ev-p"><b>{ev.whatChanged.summary}</b>{ev.whatChanged.recalculatedCells ? ` (${ev.whatChanged.recalculatedCells} cells only recalculated and are not listed).` : ''}</p>
          {ev.whatChanged.structural?.length > 0 && <ul className="ev-list">{ev.whatChanged.structural.map((s: any, i: number) => <li key={i}>{s.kind.replace('-', ' ')} on “{s.sheet}”{s.index ? ` at ${s.kind.startsWith('col') ? 'column' : 'row'} ${s.index}` : ''}{s.label ? `: ${s.label}` : ''}</li>)}</ul>}
          {ev.whatChanged.cells && (
            <table className="ev-table" data-testid="evidence-cells">
              <thead><tr><th>Cell</th><th>What</th><th>Before</th><th>After</th></tr></thead>
              <tbody>
                {ev.whatChanged.cells.map((x: any, i: number) => (
                  <tr key={i}>
                    <td><div className="mono">{x.sheet}!{x.cell}</div>{x.label && <div className="tiny muted">{x.label}</div>}</td>
                    <td>{x.type}</td>
                    <td>{x.before.value || '(empty)'}{x.before.formula && <div className="mono tiny">{x.before.formula}</div>}</td>
                    <td>{x.after.value || '(empty)'}{x.after.formula && <div className="mono tiny">{x.after.formula}</div>}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
          {ev.whatChanged.paragraphs && (
            <table className="ev-table">
              <thead><tr><th>Change</th><th>Before</th><th>After</th></tr></thead>
              <tbody>{ev.whatChanged.paragraphs.map((p: any, i: number) => <tr key={i}><td>{p.change}{p.section && <div className="tiny muted">{p.section}</div>}</td><td className="serif">{p.before ?? '—'}</td><td className="serif">{p.after ?? '—'}</td></tr>)}</tbody>
            </table>
          )}
        </Section>

        {ev.keyOutputImpact && (
          <Section n={++n} title="Impact on key outputs">
            <p className="ev-p small muted">{ev.keyOutputImpact.comparison}{ev.keyOutputImpact.note ? `. ${ev.keyOutputImpact.note}` : ''}</p>
            <table className="ev-table">
              <thead><tr><th>Output</th><th>Cell</th><th className="num">Before</th><th className="num">After</th><th className="num">Change</th></tr></thead>
              <tbody>{ev.keyOutputImpact.outputs.map((o: any) => <tr key={o.output}><td>{o.output}</td><td className="mono">{o.cell}</td><td className="num">{o.before}</td><td className="num">{o.after}</td><td className="num"><b>{o.change}</b></td></tr>)}</tbody>
            </table>
          </Section>
        )}

        <Section n={++n} title="Who authored each version">
          <table className="ev-table">
            <thead><tr><th>Version</th><th>Author</th><th>When</th><th>How / note</th><th>SHA-256</th></tr></thead>
            <tbody>{ev.versions.map((v: any) => <tr key={v.version}><td>Draft v{v.version}</td><td>{who(v.author)}</td><td>{absTime(v.at)}</td><td>{v.how}: {v.message}</td><td><Sha h={v.sha256} /></td></tr>)}</tbody>
          </table>
        </Section>

        <Section n={++n} title="Reviews and approvals">
          <table className="ev-table" data-testid="evidence-reviews">
            <thead><tr><th>Reviewer</th><th>Decision</th><th>When</th><th>Version reviewed</th><th>SHA-256 of what was reviewed</th></tr></thead>
            <tbody>
              {ev.reviews.length === 0 && <tr><td colSpan={5} className="muted">No reviews.</td></tr>}
              {ev.reviews.map((r: any, i: number) => (
                <tr key={i} className={r.dismissed ? 'dim' : ''}>
                  <td>{who(r.reviewer)}{r.comment && <div className="tiny muted">“{r.comment}”</div>}</td>
                  <td className="ev-tight">{r.decision}{r.dismissed && <div className="tiny warn-text">dismissed {r.dismissedAt ? absTime(r.dismissedAt) : ''}: {r.dismissedReason}</div>}</td>
                  <td className="ev-tight">{absTime(r.at)}</td>
                  <td>{r.reviewedVersion?.label}{!r.matchesFinalDraft && <div className="tiny warn-text">not the final draft version</div>}</td>
                  <td><Sha h={r.sha256} /></td>
                </tr>
              ))}
            </tbody>
          </table>
          <p className="ev-p small muted">Rules in force: {ev.rules.requiredApprovals} approval(s) required, authors cannot approve their own request, checks {ev.rules.checksMustPass ? 'must pass' : 'are advisory'}, approvals {ev.rules.approvalsDismissedOnNewVersion ? 'are dismissed when a new version is added' : 'are kept across versions'}{ev.rules.impactRule ? `; ${ev.rules.impactRule}` : ''}.{ev.rules.impactRuleTriggeredBy?.length ? ` Triggered by: ${ev.rules.impactRuleTriggeredBy.join(', ')}.` : ''}</p>
        </Section>

        <Section n={++n} title="Checks">
          <table className="ev-table">
            <thead><tr><th>Check</th><th>Result</th><th>Summary</th><th>Ran on</th><th>When</th></tr></thead>
            <tbody>{ev.checks.map((x: any, i: number) => <tr key={i}><td>{x.check}</td><td className={`ev-tight ${x.result === 'failed' ? 'warn-text' : ''}`}>{x.result}</td><td>{x.summary}{x.findings?.length > 0 && <ul className="ev-list tiny">{x.findings.map((f: any, j: number) => <li key={j}>{f.location}: {f.message}</li>)}</ul>}</td><td>{x.ranOn?.label}</td><td>{x.completedAt ? absTime(x.completedAt) : 'running'}</td></tr>)}</tbody>
          </table>
        </Section>

        <Section n={++n} title="Conflicts and decisions">
          {ev.conflicts.length === 0 ? <p className="ev-p muted">{c.status === 'merged' ? 'No conflicts: nothing needed a decision.' : 'Not merged yet.'}</p> : (
            <table className="ev-table" data-testid="evidence-conflicts">
              <thead><tr><th>Where</th><th>Problem</th><th>Starting point</th><th>Main</th><th>Draft</th><th>Decision</th></tr></thead>
              <tbody>{ev.conflicts.map((x: any, i: number) => <tr key={i}><td>{x.location}{x.label && <div className="tiny muted">{x.label}</div>}</td><td>{x.problem}</td><td>{x.startingPoint}</td><td>{x.main}</td><td>{x.draft}</td><td><b>{resolutionText(x.decision)}</b><div className="tiny muted">by {x.decidedBy?.name}</div></td></tr>)}</tbody>
            </table>
          )}
        </Section>

        <Section n={++n} title="Merge and self-check">
          {!ev.merge ? <p className="ev-p muted">Not merged yet.</p> : (
            <>
              <div className={ev.merge.selfCheck?.ok ? 'verified' : 'notice'} data-testid="evidence-selfcheck">
                {ev.merge.selfCheck?.ok ? <ShieldCheck size={16} /> : <ShieldAlert size={16} />}
                <div>
                  <b>{ev.merge.selfCheck?.ok ? 'Merge verified' : 'Self-check failed'}</b>
                  {ev.merge.selfCheck?.note ? `: ${ev.merge.selfCheck.note}` : ev.merge.selfCheck?.ok
                    ? `: the merged file was read back and compared with both sides; ${ev.merge.selfCheck.confirmed.fromDraft} change(s) from the draft and ${ev.merge.selfCheck.confirmed.fromMain} from Main confirmed, ${ev.merge.selfCheck.confirmed.decisions} decision(s) applied, no unexplained differences.` : ''}
                </div>
              </div>
              <p className="ev-p small">Merged {absTime(ev.merge.at)} by {who(ev.merge.by)}; writer: {ev.merge.writer}.{ev.merge.notices?.length ? ` ${ev.merge.notices.join(' ')}` : ''}</p>
              {ev.merge.refusedAttempts?.length > 0 && <p className="ev-p small warn-text">{ev.merge.refusedAttempts.length} earlier merge attempt(s) were refused by the self-check.</p>}
            </>
          )}
        </Section>

        <Section n={++n} title="Audit trail">
          <table className="ev-table">
            <thead><tr><th>When</th><th>Who</th><th>Event</th></tr></thead>
            <tbody>{ev.auditTrail.map((e: any, i: number) => <tr key={i}><td className="nowrap">{absTime(e.at)}</td><td>{e.by?.name ?? 'System'}</td><td>{e.event.replace(/^cr\./, '').replace(/_/g, ' ')}{e.data?.body ? `: “${e.data.body}”` : e.data?.excerpt ? `: “${e.data.excerpt}”` : e.data?.message ? `: ${e.data.message}` : ''}</td></tr>)}</tbody>
          </table>
          <p className="ev-p tiny muted">{ev.comments.threads} comment thread(s), {ev.comments.resolved} resolved.</p>
        </Section>
      </div>
    </div>
  );
}
