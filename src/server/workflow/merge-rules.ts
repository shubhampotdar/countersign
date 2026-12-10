/**
 * Whether a change request may be merged: approvals, requested changes,
 * checks, and the workspace's impact rule (a large enough move in a
 * percentage key output needs a named approver). Also what the change does
 * to the key outputs, since the impact rule is judged on that.
 */
import type { OutputImpact, Resolutions } from '../../engine';
import type { ImpactRule } from '../../shared/api/change-requests';
import type { Impact } from '../../shared/api/records';
import type { MergeRow } from '../db/tables/merges';
import type { ReviewRow } from '../db/tables/reviews';
import { plural, sentence } from '../text';
import { expectedChecks, latestChecks } from './checks';
import type { WorkflowCore } from './core';
import { keyOutputs, outputImpact } from './key-outputs';
import { computeMerge, mergeChecks } from './merge-plan';

export interface MergeBlockers {
  /** every reason the merge is not allowed yet, as sentences for the page */
  blockers: string[];
  approvals: number;
  required: number;
}

/** The latest review of each user, dismissed ones included (callers check `dismissed`). */
export function reviewState(core: WorkflowCore, crId: number): Map<string, ReviewRow> {
  const reviews = core.db.reviews.ofChangeRequest(crId);
  const latest = new Map<string, ReviewRow>();
  for (const review of reviews) latest.set(review.userId, review);
  return latest;
}

/** Approvals, requested changes and checks. The impact rule is added by `allBlockers`. */
export function mergeBlockers(core: WorkflowCore, crId: number): MergeBlockers {
  const { records } = core;
  const cr = records.cr(crId);
  const workspace = records.workspace(cr.workspaceId);
  const draft = records.draft(cr.draftId);
  const blockers: string[] = [];
  if (cr.status !== 'open')
    blockers.push(cr.status === 'merged' ? 'Already merged.' : 'This change request is closed.');
  const latest = [...reviewState(core, crId).values()];
  const approvals = latest.filter(
    (r) => r.state === 'approved' && !r.dismissed && r.userId !== cr.authorId,
  ).length;
  const missing = workspace.requiredApprovals - approvals;
  if (missing > 0)
    blockers.push(
      `Needs ${plural(missing, 'more approval')} (the author cannot approve their own request).`,
    );
  const changesRequested = latest.filter((r) => r.state === 'changes_requested' && !r.dismissed);
  if (changesRequested.length)
    blockers.push(
      `${changesRequested.map((r) => records.user(r.userId).name).join(', ')} requested changes.`,
    );
  if (workspace.requireChecks) {
    // the built-in checks; reported ones count only when required by name, below
    const checks = latestChecks(core, crId, draft.headVersionId).filter(
      (c) => c.source === 'built-in',
    );
    if (!checks.length) blockers.push('Checks have not run yet.');
    if (checks.some((c) => c.status === 'running')) blockers.push('Checks are still running.');
    const failed = checks.filter((c) => c.status === 'failed');
    if (failed.length)
      blockers.push(
        `${plural(failed.length, 'check')} failed: ${failed.map((c) => c.name).join(', ')}.`,
      );
    // a check that did not run has not passed; an owner who accepts that turns the rule off
    for (const check of checks.filter((c) => c.status === 'not-run'))
      blockers.push(`The check “${check.name}” did not run. ${sentence(check.summary)}`.trimEnd());
  }
  const expected = expectedChecks(core, crId);
  if (expected.length)
    blockers.push(
      `${plural(expected.length, 'required check')} not passed yet: ${expected.join(', ')}.`,
    );
  return { blockers, approvals, required: workspace.requiredApprovals };
}

/**
 * What this change request does to the key outputs. When Main has not moved,
 * or the merge is clean, this is "Main now -> Main after merging". When there
 * are undecided conflicts it falls back to "starting point -> draft". For a
 * merged request it is what was recorded at merge time.
 */
export async function crImpact(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions = {},
): Promise<Impact | null> {
  const { records } = core;
  const cr = records.cr(crId);
  const file = records.file(cr.fileId);
  if (file.kind !== 'xlsx' || !keyOutputs(core, file.id).length) return null;
  if (cr.status === 'merged') {
    const recorded = core.db.merges.succeeded(crId);
    if (recorded?.impact) return backfillDrivers(core, recorded, JSON.parse(recorded.impact));
  }
  const plan = await computeMerge(core, crId, resolutions);
  const base = { blob: plan.base.blob };
  const head = { blob: plan.head.blob };
  if (!plan.key) {
    return {
      mode: 'merge',
      from: `Main v${plan.main.number}`,
      to: 'after merging',
      rows: await outputImpact(core, file.id, base, head),
      note: null,
    };
  }
  if (plan.unresolved.length === 0) {
    // drivers point into the draft's own versions, which the Changes view shows
    const rows = await outputImpact(
      core,
      file.id,
      { blob: plan.main.blob },
      { merge: plan.key },
      { before: base, after: head },
    );
    return {
      mode: 'merge',
      from: `Main v${plan.main.number}`,
      to: 'after merging',
      rows,
      note: null,
    };
  }
  return {
    mode: 'draft',
    from: `Starting point (Main v${plan.base.number})`,
    to: 'this draft',
    rows: await outputImpact(core, file.id, base, head),
    note: `Main has changed since this draft started and ${plural(plan.unresolved.length, 'conflict')} still need a decision, so these are the draft's own changes; the resolution screen shows the outputs after merging.`,
  };
}

/**
 * Merge records written before outputs were traced to their drivers have
 * moved outputs without drivers. Trace them now (Main before the merge ->
 * Main after it) and point the drivers at the draft's own versions, which is
 * what the Changes view of a merged request shows.
 */
async function backfillDrivers(
  core: WorkflowCore,
  recorded: MergeRow,
  impact: Impact,
): Promise<Impact> {
  const needsDrivers = impact.rows.some((r) => r.changed && !r.drivers);
  if (!needsDrivers || !recorded.mergedVersionId) return impact;
  const { records } = core;
  const cr = records.cr(recorded.crId);
  const draft = records.draft(cr.draftId);
  const at = (versionId: number) => ({ blob: records.version(versionId).blob });
  const fresh = await outputImpact(
    core,
    cr.fileId,
    at(recorded.mainVersionId),
    at(recorded.mergedVersionId),
    { before: at(draft.baseVersionId), after: at(draft.headVersionId) },
  );
  const byId = new Map(fresh.map((r) => [r.id, r]));
  const rows = impact.rows.map((r: OutputImpact) =>
    r.changed ? { ...r, drivers: byId.get(r.id)?.drivers ?? [] } : r,
  );
  return { ...impact, rows };
}

/** The workspace's impact rule applied to a change request; null when the workspace has none. */
export async function impactRule(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions = {},
): Promise<ImpactRule | null> {
  const { records } = core;
  const cr = records.cr(crId);
  const workspace = records.workspace(cr.workspaceId);
  const limit = workspace.impactBps;
  if (!limit || !workspace.impactApprover) return null;
  const approver = records.user(workspace.impactApprover);
  const impact = await crImpact(core, crId, resolutions);
  if (!impact)
    return {
      bps: limit,
      approver: approver.id,
      approverName: approver.name,
      triggered: [],
      satisfied: true,
      applies: false,
    };
  const rows = [...impact.rows];
  if (impact.mode === 'draft') {
    // conflicts undecided: also look at the merge with Main's values kept, and take the larger move
    const plan = await computeMerge(core, crId, resolutions);
    if (plan.key)
      rows.push(
        ...(await outputImpact(core, cr.fileId, { blob: plan.main.blob }, { merge: plan.key })),
      );
  }
  const largest = new Map<number, { row: OutputImpact; bps: number }>();
  for (const row of rows) {
    if (row.kind !== 'percent' || row.bps === null || Math.abs(row.bps) <= limit) continue;
    const previous = largest.get(row.id);
    if (!previous || Math.abs(row.bps) > Math.abs(previous.bps))
      largest.set(row.id, { row, bps: row.bps });
  }
  const latest = reviewState(core, crId).get(approver.id);
  const satisfied = !!latest && latest.state === 'approved' && !latest.dismissed;
  return {
    bps: limit,
    approver: approver.id,
    approverName: approver.name,
    approverTitle: approver.title,
    applies: true,
    triggered: [...largest.values()].map(({ row, bps }) => ({
      id: row.id,
      label: row.label,
      bps,
      deltaText: row.deltaText,
    })),
    satisfied,
  };
}

/** Every reason a change request cannot be merged yet, including the impact rule. */
export async function allBlockers(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions = {},
): Promise<MergeBlockers & { rule: ImpactRule | null }> {
  const base = mergeBlockers(core, crId);
  const isOpen = core.records.cr(crId).status === 'open';
  const rule = isOpen ? await impactRule(core, crId, resolutions) : null;
  const blockers = [...base.blockers];
  // the checks on the file the merge would write, where checks are required
  const workspace = core.records.workspace(core.records.cr(crId).workspaceId);
  if (isOpen && workspace.requireChecks)
    for (const check of await mergeChecks(core, crId, resolutions)) {
      if (check.status === 'failed')
        blockers.push(`The check “${check.name}” failed when merged: ${sentence(check.summary)}`);
      if (check.status === 'not-run')
        blockers.push(
          `The check “${check.name}” did not run when merged. ${sentence(check.summary)}`.trimEnd(),
        );
    }
  if (rule && rule.triggered.length && !rule.satisfied) {
    const moves = rule.triggered.map((t) => `${t.label} ${t.deltaText}`).join(', ');
    blockers.push(
      `${moves} moves more than ${rule.bps} bps, so ${rule.approverName} (${rule.approverTitle}) must approve.`,
    );
  }
  return { ...base, blockers, rule };
}
