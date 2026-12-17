/**
 * The rules form's value, and what to do when the rules change under it: the person's changes go
 * on the newest rules item by item (each rule, each required check, each check's reporter), a rule
 * both changed differently is a clash to choose, and what changed underneath is said in words.
 */
import type { WorkspaceRecord } from '../../../shared/api/records';
import { listChanges, rebaseList, rebaseMap, type Clash } from '../../rebase';

export interface RulesForm {
  requiredApprovals: number;
  requireChecks: boolean;
  dismissStaleApprovals: boolean;
  /** as typed; empty turns the impact rule off */
  impactBps: string;
  /** a user id; empty turns the impact rule off */
  impactApprover: string;
  onlyOwnersMerge: boolean;
  /** in a Word merge, edits to different sentences of one paragraph are combined, not asked about */
  combineWords: boolean;
  /** as typed, one name per line */
  requiredChecks: string;
  /** whose reports alone count, by check name; kept for names typed again, sent only for those listed */
  reporters: Record<string, string>;
}

/** The rules that hold one value each. */
type Single = Omit<RulesForm, 'requiredChecks' | 'reporters'>;
type SingleRule = keyof Single;

/** The names typed, one per line: blank lines and surrounding spaces dropped, each name once. */
export function checkNames(typed: string): string[] {
  return [
    ...new Set(
      typed
        .split('\n')
        .map((line) => line.trim())
        .filter(Boolean),
    ),
  ];
}

export function rulesForm(workspace: WorkspaceRecord): RulesForm {
  return {
    requiredApprovals: workspace.requiredApprovals,
    requireChecks: Boolean(workspace.requireChecks),
    dismissStaleApprovals: Boolean(workspace.dismissStaleApprovals),
    impactBps: workspace.impactBps === null ? '' : String(workspace.impactBps),
    impactApprover: workspace.impactApprover ?? '',
    onlyOwnersMerge: workspace.onlyOwnersMerge,
    combineWords: workspace.combineWords,
    requiredChecks: workspace.requiredChecks.join('\n'),
    reporters: Object.fromEntries(
      Object.entries(workspace.requiredCheckReporters).flatMap(([check, userId]) =>
        userId ? [[check, userId]] : [],
      ),
    ),
  };
}

function single({ requiredChecks: _checks, reporters: _reporters, ...rest }: RulesForm): Single {
  return rest;
}

/** A rule both people changed, differently: which value to keep is the person's to choose. */
export type RulesClash =
  | { rule: SingleRule; mine: Single[SingleRule]; theirs: Single[SingleRule] }
  | { rule: 'reporter'; check: string; mine: string | undefined; theirs: string | undefined };

export interface RebasedRules {
  form: RulesForm;
  clashes: RulesClash[];
}

/** `form`, edited from `shown`, put on `newest`. */
export function rebaseRules(form: RulesForm, shown: RulesForm, newest: RulesForm): RebasedRules {
  const singles = rebaseMap<Single[SingleRule]>(single(shown), single(form), single(newest));
  const reporters = rebaseMap(shown.reporters, form.reporters, newest.reporters);
  const checks = rebaseList(
    checkNames(shown.requiredChecks),
    checkNames(form.requiredChecks),
    checkNames(newest.requiredChecks),
  );
  return {
    form: {
      ...(singles.value as Single),
      requiredChecks: checks.join('\n'),
      reporters: reporters.value,
    },
    clashes: [
      ...singles.clashes.map((c) => ({ ...c, rule: c.key as SingleRule }) as RulesClash),
      ...reporters.clashes.map((c: Clash<string>): RulesClash => ({
        rule: 'reporter',
        check: c.key,
        mine: c.mine,
        theirs: c.theirs,
      })),
    ],
  };
}

/** The clash chosen: `form` with that rule set to the value kept. */
export function choose(form: RulesForm, clash: RulesClash, keep: 'mine' | 'theirs'): RulesForm {
  const value = clash[keep];
  if (clash.rule !== 'reporter') return { ...form, [clash.rule]: value };
  const { [clash.check]: _was, ...others } = form.reporters;
  return {
    ...form,
    reporters: typeof value === 'string' ? { ...others, [clash.check]: value } : others,
  };
}

export const RULE_NAMES: Record<SingleRule, string> = {
  requiredApprovals: 'Required approvals',
  requireChecks: 'Checks must pass before merging',
  dismissStaleApprovals: 'Approvals stop counting when the author adds a version',
  impactBps: 'Sign-off by impact: basis points',
  impactApprover: 'Sign-off by impact: approver',
  onlyOwnersMerge: 'Only owners can merge',
  combineWords: 'Combine edits to different sentences in one paragraph',
};

/** A rule's value in words; `nameOf` turns a user id into a name. */
export function ruleValue(
  clash: RulesClash,
  value: RulesClash['mine'],
  nameOf: (id: string) => string,
): string {
  if (value === undefined || value === '') return clash.rule === 'reporter' ? 'anyone' : 'off';
  if (typeof value === 'boolean') return value ? 'on' : 'off';
  if (clash.rule === 'reporter' || clash.rule === 'impactApprover') return nameOf(String(value));
  return String(value);
}

/** What changed from `shown` to `newest`, one short sentence each. */
export function changedUnderneath(
  shown: RulesForm,
  newest: RulesForm,
  nameOf: (id: string) => string,
): string[] {
  const said: string[] = [];
  const before = single(shown);
  const after = single(newest);
  for (const rule of Object.keys(RULE_NAMES) as SingleRule[]) {
    if (before[rule] === after[rule]) continue;
    const clash = { rule, mine: before[rule], theirs: after[rule] } as RulesClash;
    said.push(
      `${RULE_NAMES[rule]}: ${ruleValue(clash, before[rule], nameOf)} → ${ruleValue(clash, after[rule], nameOf)}`,
    );
  }
  const checks = listChanges(checkNames(shown.requiredChecks), checkNames(newest.requiredChecks));
  for (const check of checks.added) said.push(`“${check}” added to the checks that must pass`);
  for (const check of checks.removed) said.push(`“${check}” no longer has to pass`);
  for (const check of new Set([
    ...Object.keys(shown.reporters),
    ...Object.keys(newest.reporters),
  ])) {
    const was = shown.reporters[check];
    const now = newest.reporters[check];
    if (was === now) continue;
    said.push(
      now
        ? `Reports for “${check}” now count only from ${nameOf(now)}`
        : `Anyone’s reports now count for “${check}”`,
    );
  }
  return said;
}
