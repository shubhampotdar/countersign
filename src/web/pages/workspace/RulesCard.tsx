/**
 * The rules for merging into Main: approvals, checks, stale approvals, who may merge and sign-off
 * by impact, and whose reports count for each required check. Owners change them; everyone else sees them with the controls disabled.
 */
import { useId, useState, type ReactElement } from 'react';
import { listPeople } from '../../../shared/api/members';
import type { User, WorkspaceRecord } from '../../../shared/api/records';
import { T } from '../../../shared/glossary';
import { updateWorkspaceSettings } from '../../../shared/api/workspaces';
import { call } from '../../api/call';
import { conflictReason } from '../../api/client';
import { useAction } from '../../api/hooks';
import { usePages } from '../../api/usePages';
import { MoreButton } from '../../components/MoreButton';
import { nameOf, usePeople } from '../../people';
import { useToast } from '../../toast';
import { serverFieldErrors, type FieldErrors } from '../../identity/form';
import { CheckReporters, reporterField } from './CheckReporters';
import { RulesUnderneath, type Underneath } from './RulesUnderneath';
import {
  changedUnderneath,
  checkNames,
  rebaseRules,
  rulesForm,
  choose,
  type RulesClash,
  type RulesForm,
} from './rules-form';
import { BusyButton } from '../../components/BusyButton';

/** The choices for how many approvals a merge needs. */
const APPROVAL_CHOICES = [1, 2, 3];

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
  const personOf = usePeople();
  const nameFor = (id: string): string => nameOf(personOf(id));
  const [form, setForm] = useState(() => rulesForm(workspace));
  /** the rules the form was started from, which a save names by their revision */
  const [shown, setShown] = useState(() => ({
    revision: workspace.settingsRevision,
    form: rulesForm(workspace),
  }));
  /** rules both changed differently, until the person chooses */
  const [clashes, setClashes] = useState<RulesClash[]>([]);
  /** what changed under the form since it was started, said until the person saves */
  const [underneath, setUnderneath] = useState<Underneath | null>(null);
  // newer rules arrived (someone else saved): the person's changes go on them, item by item
  if (workspace.settingsRevision !== shown.revision) {
    const newest = rulesForm(workspace);
    const rebased = rebaseRules(form, shown.form, newest);
    setForm(rebased.form);
    setClashes(rebased.clashes);
    setUnderneath((was) => ({
      words: was?.words ?? null,
      changes: [...(was?.changes ?? []), ...changedUnderneath(shown.form, newest, nameFor)],
    }));
    setShown({ revision: workspace.settingsRevision, form: newest });
  }
  // the sign-off is an approval, so only the workspace's members who may review can give it
  const members = usePages(listPeople, {
    query: { workspace: String(workspace.id), can: 'review' },
  });
  const approvers: Pick<User, 'id' | 'name' | 'title'>[] = [...(members.items ?? [])];
  // an approver set before they lost the right to review stays shown, so it can be changed
  const chosen = form.impactApprover;
  if (chosen && members.items && !members.more && !approvers.some((u) => u.id === chosen)) {
    approvers.push({
      id: chosen,
      name: `${nameOf(personOf(chosen))} (may no longer review)`,
      title: '',
    });
  }
  const { busy, failed, run } = useAction();
  const [errors, setErrors] = useState<FieldErrors>({});
  const checks = checkNames(form.requiredChecks);
  const requiredChecksHint = useId();
  const staleApprovalsHint = useId();
  const combineWordsHint = useId();
  const update = (change: Partial<RulesForm>): void =>
    setForm((current) => ({ ...current, ...change }));
  const save = (): Promise<boolean> => {
    setErrors({});
    const { reporters, ...rules } = form;
    return run(
      async () => {
        const saved = await call(updateWorkspaceSettings, {
          params: { id: workspace.id },
          body: {
            ...rules,
            // refused if someone changed the rules since: nobody's change is undone unseen
            settingsRevision: shown.revision,
            impactBps: form.impactBps === '' ? null : Number(form.impactBps),
            impactApprover: form.impactApprover || null,
            requiredChecks: checks,
            // the whole map: only checks still required, and only those with someone chosen
            requiredCheckReporters: Object.fromEntries(
              checks.flatMap((check) => (reporters[check] ? [[check, reporters[check]]] : [])),
            ),
          },
        });
        // the form now starts from what was saved: loading it again changes nothing underneath
        setShown({ revision: saved.settingsRevision, form: rulesForm(saved) });
        setForm(rulesForm(saved));
        setUnderneath(null);
        toast('ok', 'Rules saved');
        onSaved();
      },
      (error) => {
        if (conflictReason(error) === 'changed_since_shown') {
          // said beside Save, with what changed, once the newest rules are loaded
          setUnderneath((was) => ({ words: error.message, changes: was?.changes ?? [] }));
          onSaved();
          return true;
        }
        // a refusal about one check's reporter is shown on its row rather than as a toast
        const refused = serverFieldErrors(error);
        const onRows = checks.some((check) => refused[reporterField(check)]);
        if (onRows) setErrors(refused);
        return onRows;
      },
    );
  };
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
          {T.changeRequest.toLowerCase()}. Approvals from anyone who wrote part of a change do not
          count.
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
        <div className="col" style={{ gap: 2 }}>
          <label className="toggle">
            <input
              type="checkbox"
              checked={form.dismissStaleApprovals}
              onChange={(e) => update({ dismissStaleApprovals: e.target.checked })}
              aria-describedby={staleApprovalsHint}
            />{' '}
            Approvals stop counting when the author adds a version
          </label>
          <span id={staleApprovalsHint} className="small muted">
            A version added by anyone else always stops approvals counting, whatever this says.
          </span>
        </div>
        <label className="toggle">
          <input
            type="checkbox"
            checked={form.onlyOwnersMerge}
            onChange={(e) => update({ onlyOwnersMerge: e.target.checked })}
          />{' '}
          Only owners can merge (editors cannot)
        </label>
        <div className="col" style={{ gap: 2 }}>
          <label className="toggle">
            <input
              type="checkbox"
              checked={form.combineWords}
              onChange={(e) => update({ combineWords: e.target.checked })}
              aria-describedby={combineWordsHint}
            />{' '}
            Combine edits to different sentences in one paragraph
          </label>
          <span id={combineWordsHint} className="small muted">
            In Word documents. When off, a paragraph Main and the draft both edited, even in
            different sentences, is a conflict to decide before merging.
          </span>
        </div>
        <div className="col" style={{ gap: 4 }}>
          <label className="field">
            Checks that must pass
            <textarea
              className="textarea"
              rows={3}
              value={form.requiredChecks}
              onChange={(e) => update({ requiredChecks: e.target.value })}
              placeholder={'Reconciliation\nModel lint'}
              aria-describedby={requiredChecksHint}
            />
          </label>
          <span id={requiredChecksHint} className="small muted">
            One name per line, as the reporting system names it. Each must have passed on the
            version under review before merging.
          </span>
        </div>
        <CheckReporters
          workspaceId={workspace.id}
          checks={checks}
          chosen={form.reporters}
          errors={errors}
          onChange={(check, userId) =>
            update({ reporters: { ...form.reporters, [check]: userId } })
          }
        />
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
            {approvers.map((u) => (
              <option key={u.id} value={u.id}>
                {u.name}
                {u.title ? ` · ${u.title}` : ''}
              </option>
            ))}
          </select>
          <MoreButton
            more={members.more}
            busy={members.loadingMore}
            error={members.error}
            label="Show more people"
          />
        </div>
        {underneath || clashes.length > 0 ? (
          <RulesUnderneath
            underneath={underneath}
            clashes={clashes}
            nameOf={nameFor}
            onChoose={(clash, keep) => {
              setForm((current) => choose(current, clash, keep));
              setClashes((all) => all.filter((c) => c !== clash));
            }}
          />
        ) : null}
        {editable ? (
          <div>
            <BusyButton
              type="button"
              className="btn primary"
              // a rule both changed differently is chosen first
              busy={busy}
              failed={failed}
              disabled={clashes.length > 0}
              onClick={() => void save()}
            >
              Save rules
            </BusyButton>
          </div>
        ) : null}
      </fieldset>
    </div>
  );
}
