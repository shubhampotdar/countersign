/**
 * The rules for merging into Main: approvals, checks, stale approvals, who may merge and sign-off
 * by impact. Owners change them; everyone else sees them with the controls disabled.
 */
import { useState, type ReactElement } from 'react';
import type { WorkspaceRecord } from '../../../shared/api/records';
import { T } from '../../../shared/glossary';
import { updateWorkspaceSettings } from '../../../shared/api/workspaces';
import { call } from '../../api/call';
import { useAction } from '../../api/hooks';
import { useSession } from '../../session';
import { useToast } from '../../toast';

/** The choices for how many approvals a merge needs. */
const APPROVAL_CHOICES = [1, 2, 3];

interface RulesForm {
  requiredApprovals: number;
  requireChecks: boolean;
  dismissStaleApprovals: boolean;
  /** as typed; empty turns the impact rule off */
  impactBps: string;
  /** a user id; empty turns the impact rule off */
  impactApprover: string;
  onlyOwnersMerge: boolean;
}

function rulesForm(workspace: WorkspaceRecord): RulesForm {
  return {
    requiredApprovals: workspace.requiredApprovals,
    requireChecks: Boolean(workspace.requireChecks),
    dismissStaleApprovals: Boolean(workspace.dismissStaleApprovals),
    impactBps: workspace.impactBps === null ? '' : String(workspace.impactBps),
    impactApprover: workspace.impactApprover ?? '',
    onlyOwnersMerge: workspace.onlyOwnersMerge,
  };
}

export function RulesCard({
  workspace,
  editable = true,
  onSaved,
}: {
  workspace: WorkspaceRecord;
  /** false: shown for reading, with every control disabled */
  editable?: boolean;
  onSaved: () => void;
}): ReactElement {
  const toast = useToast();
  const { boot } = useSession();
  const [form, setForm] = useState(() => rulesForm(workspace));
  const { busy, run } = useAction();
  const update = (change: Partial<RulesForm>): void =>
    setForm((current) => ({ ...current, ...change }));
  const save = (): Promise<boolean> =>
    run(async () => {
      await call(updateWorkspaceSettings, {
        params: { id: workspace.id },
        body: {
          ...form,
          impactBps: form.impactBps === '' ? null : Number(form.impactBps),
          impactApprover: form.impactApprover || null,
        },
      });
      toast('ok', 'Rules saved');
      onSaved();
    });
  return (
    <div className="card">
      <div className="card-h">
        <h3>Rules for merging into {T.main}</h3>
      </div>
      <fieldset
        className="card-b col plain-fieldset"
        style={{ gap: 16, maxWidth: 560 }}
        disabled={!editable}
      >
        <div className="banner info small">
          {T.main} is protected: it can only change through an approved{' '}
          {T.changeRequest.toLowerCase()}. The author can never approve their own request.
        </div>
        <label className="field">
          Required approvals
          <select
            className="select"
            value={form.requiredApprovals}
            onChange={(e) => update({ requiredApprovals: Number(e.target.value) })}
          >
            {APPROVAL_CHOICES.map((n) => (
              <option key={n} value={n}>
                {n}
              </option>
            ))}
          </select>
        </label>
        <label className="toggle">
          <input
            type="checkbox"
            checked={form.requireChecks}
            onChange={(e) => update({ requireChecks: e.target.checked })}
          />{' '}
          Checks must pass before merging
        </label>
        <label className="toggle">
          <input
            type="checkbox"
            checked={form.dismissStaleApprovals}
            onChange={(e) => update({ dismissStaleApprovals: e.target.checked })}
          />{' '}
          Dismiss approvals when a new version is added
        </label>
        <label className="toggle">
          <input
            type="checkbox"
            checked={form.onlyOwnersMerge}
            onChange={(e) => update({ onlyOwnersMerge: e.target.checked })}
          />{' '}
          Only owners can merge (editors cannot)
        </label>
        <div className="hr" />
        <div className="bold">Sign-off by impact</div>
        <div className="small muted" style={{ marginTop: -8 }}>
          Route big moves in the key outputs (set on each workbook’s Key outputs tab) to a named
          senior person. Applies to outputs shown as percentages, such as IRR; checked again on the
          final merged numbers.
        </div>
        <div className="row" style={{ flexWrap: 'wrap' }}>
          <span>A move of more than</span>
          <input
            className="input"
            style={{ width: 90 }}
            type="number"
            min={1}
            value={form.impactBps}
            onChange={(e) => update({ impactBps: e.target.value })}
            placeholder="off"
            aria-label="Basis points"
            data-testid="rule-bps"
          />
          <span>bps needs approval from</span>
          <select
            className="select"
            style={{ width: 260 }}
            value={form.impactApprover}
            onChange={(e) => update({ impactApprover: e.target.value })}
            aria-label="Approver"
            data-testid="rule-approver"
          >
            <option value="">(nobody: rule off)</option>
            {boot?.users.map((u) => (
              <option key={u.id} value={u.id}>
                {u.name} · {u.title}
              </option>
            ))}
          </select>
        </div>
        {editable ? (
          <div>
            <button
              type="button"
              className="btn primary"
              disabled={busy}
              onClick={() => void save()}
            >
              Save rules
            </button>
          </div>
        ) : null}
      </fieldset>
    </div>
  );
}
