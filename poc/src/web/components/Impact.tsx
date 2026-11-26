import { Gauge, Info, ShieldAlert, ShieldCheck } from 'lucide-react';

export interface ImpactRow {
  id: number; label: string; kind: string;
  before: { text: string; sheet: string; addr: string } | null;
  after: { text: string; sheet: string; addr: string } | null;
  bps: number | null; deltaText: string; changed: boolean;
}
export interface Impact { mode: string; from: string; to: string; rows: ImpactRow[]; note: string | null }
export interface Rule { bps: number; approver: string; approverName: string; approverTitle?: string; triggered: { id: number; label: string; bps: number; deltaText: string }[]; satisfied: boolean; applies: boolean }

/** "What this does to the outputs": key outputs before and after, with the change in bps for rates. */
export function ImpactPanel({ impact, rule, title = 'What this does to the outputs', compact, testId = 'impact-panel' }: {
  impact: Impact | null; rule?: Rule | null; title?: string; compact?: boolean; testId?: string;
}) {
  if (!impact) return null;
  const triggered = new Set((rule?.triggered ?? []).map((t) => t.id));
  const anyChange = impact.rows.some((r) => r.changed);
  return (
    <div className="card impact" data-testid={testId}>
      <div className="card-h">
        <Gauge size={16} />
        <h3 className="grow">{title}</h3>
        <span className="small muted">{impact.from} → {impact.to}</span>
      </div>
      <table className="impact-table">
        <thead>
          <tr><th>Key output</th><th className="num">{shortLabel(impact.from)}</th><th className="num">{shortLabel(impact.to)}</th><th className="num">Change</th></tr>
        </thead>
        <tbody>
          {impact.rows.map((r) => (
            <tr key={r.id} className={`${r.changed ? 'changed' : 'same'} ${triggered.has(r.id) ? 'flag' : ''}`}>
              <td>
                <div className="bold">{r.label}</div>
                {!compact && <div className="tiny muted mono">{(r.after ?? r.before)?.sheet}!{(r.after ?? r.before)?.addr}</div>}
              </td>
              <td className="num">{r.before?.text ?? '—'}</td>
              <td className="num bold">{r.after?.text ?? '—'}</td>
              <td className={`num delta ${r.changed ? (r.deltaText.startsWith('−') ? 'down' : 'up') : ''}`}>
                {r.deltaText}
                {triggered.has(r.id) && <span className="tag warn" style={{ marginLeft: 6 }}>&gt; {rule!.bps} bps</span>}
              </td>
            </tr>
          ))}
        </tbody>
      </table>
      {(impact.note || !anyChange || rule?.applies) && (
        <div className="impact-foot small">
          {impact.note && <div className="row muted" style={{ alignItems: 'flex-start' }}><Info size={14} style={{ flex: 'none', marginTop: 2 }} /> {impact.note}</div>}
          {!anyChange && <div className="muted">None of the key outputs move.</div>}
          {rule?.applies && (rule.triggered.length
            ? <div className={`row ${rule.satisfied ? '' : 'warn-text'}`} data-testid="impact-rule">{rule.satisfied ? <ShieldCheck size={14} /> : <ShieldAlert size={14} />} Moves of more than {rule.bps} bps need approval from <b>{rule.approverName}</b>{rule.approverTitle ? ` (${rule.approverTitle})` : ''}: {rule.satisfied ? 'approved.' : 'not yet approved.'}</div>
            : <div className="row muted" data-testid="impact-rule"><ShieldCheck size={14} /> No percentage output moves more than {rule.bps} bps, so {rule.approverName}’s sign-off is not required.</div>)}
        </div>
      )}
    </div>
  );
}

function shortLabel(s: string) {
  return s.replace(/^Starting point \((.*)\)$/, '$1');
}
