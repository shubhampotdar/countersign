/**
 * Whether a change request may be merged: approvals, requested changes,
 * checks, and the workspace's impact rule (a large enough move in a
 * percentage key output needs a named approver). Also what the change does
 * to the key outputs, since the impact rule is judged on that.
 */
import type { OutputImpact, Resolutions } from '../../engine';
import type { MergeRow, ReviewRow } from '../rows';
import { plural } from '../text';
import { latestChecks } from './checks';
import type { WorkflowCore } from './core';
import { type ImpactReport, keyOutputs, outputImpact, refocusDrivers } from './key-outputs';
import { computeMerge } from './merge-plan';
import { asWorkbook } from './model-cache';

export interface MergeBlockers {
  /** every reason the merge is not allowed yet, as sentences for the page */
  blockers: string[];
  approvals: number;
  required: number;
}

export interface ImpactRuleStatus {
  bps: number;
  approver: string;
  approverName: string;
  approverTitle?: string;
  /** false when the file has no key outputs to judge */
  applies: boolean;
  /** outputs that moved by more than `bps` */
  triggered: Array<{ id: number; label: string; bps: number; deltaText: string }>;
  /** the approver's latest review is a current approval */
  satisfied: boolean;
}

/** The latest review of each user, dismissed ones included (callers check `dismissed`). */
export function reviewState(core: WorkflowCore, crId: number): Map<string, ReviewRow> {
  const reviews = core.db.all<ReviewRow>('SELECT * FROM reviews WHERE cr_id = ? ORDER BY id', crId);
  const latest = new Map<string, ReviewRow>();
  for (const review of reviews) latest.set(review.user_id, review);
  return latest;
}

/** Approvals, requested changes and checks. The impact rule is added by `allBlockers`. */
export function mergeBlockers(core: WorkflowCore, crId: number): MergeBlockers {
  const { records } = core;
  const cr = records.cr(crId);
  const workspace = records.workspace(cr.workspace_id);
  const draft = records.draft(cr.draft_id);
  const blockers: string[] = [];
  if (cr.status !== 'open')
    blockers.push(cr.status === 'merged' ? 'Already merged.' : 'This change request is closed.');
  const latest = [...reviewState(core, crId).values()];
  const approvals = latest.filter(
    (r) => r.state === 'approved' && !r.dismissed && r.user_id !== cr.author_id,
  ).length;
  const missing = workspace.required_approvals - approvals;
  if (missing > 0)
    blockers.push(
      `Needs ${plural(missing, 'more approval')} (the author cannot approve their own request).`,
    );
  const changesRequested = latest.filter((r) => r.state === 'changes_requested' && !r.dismissed);
  if (changesRequested.length)
    blockers.push(
      `${changesRequested.map((r) => records.user(r.user_id).name).join(', ')} requested changes.`,
    );
  if (workspace.require_checks) {
    const checks = latestChecks(core, crId, draft.head_version_id);
    if (!checks.length) blockers.push('Checks have not run yet.');
    if (checks.some((c) => c.status === 'running')) blockers.push('Checks are still running.');
    const failed = checks.filter((c) => c.status === 'failed');
    if (failed.length)
      blockers.push(
        `${plural(failed.length, 'check')} failed: ${failed.map((c) => c.name).join(', ')}.`,
      );
  }
  return { blockers, approvals, required: workspace.required_approvals };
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
): Promise<ImpactReport | null> {
  const { records, models } = core;
  const cr = records.cr(crId);
  const file = records.file(cr.file_id);
  if (file.kind !== 'xlsx' || !keyOutputs(core, file.id).length) return null;
  if (cr.status === 'merged') {
    const recorded = core.db.get<MergeRow>(
      'SELECT * FROM merges WHERE cr_id = ? AND ok = 1 ORDER BY id DESC LIMIT 1',
      crId,
    );
    if (recorded?.impact) return backfillDrivers(core, recorded, JSON.parse(recorded.impact));
  }
  const plan = await computeMerge(core, crId, resolutions);
  const baseModel = await models.get('xlsx', plan.base.blob);
  const headModel = await models.get('xlsx', plan.head.blob);
  if (!plan.result) {
    return {
      mode: 'merge',
      from: `Main v${plan.main.number}`,
      to: 'after merging',
      rows: await outputImpact(core, file.id, baseModel, headModel),
      note: null,
    };
  }
  if (plan.unresolved.length === 0) {
    const mainModel = await models.get('xlsx', plan.main.blob);
    const mergedModel = asWorkbook(plan.result.model);
    const rows = refocusDrivers(
      core,
      await outputImpact(core, file.id, mainModel, mergedModel),
      { before: mainModel, after: mergedModel },
      { before: baseModel, after: headModel },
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
    rows: await outputImpact(core, file.id, baseModel, headModel),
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
  impact: ImpactReport,
): Promise<ImpactReport> {
  const needsDrivers = impact.rows.some((r) => r.changed && !r.drivers);
  if (!needsDrivers || !recorded.merged_version_id) return impact;
  const { records, models } = core;
  const cr = records.cr(recorded.cr_id);
  const draft = records.draft(cr.draft_id);
  const [mainBefore, mainAfter, base, head] = await Promise.all(
    [
      records.version(recorded.main_version_id),
      records.version(recorded.merged_version_id),
      records.version(draft.base_version_id),
      records.version(draft.head_version_id),
    ].map((v) => models.get('xlsx', v.blob)),
  );
  const fresh = await outputImpact(core, cr.file_id, mainBefore, mainAfter);
  const refocused = refocusDrivers(
    core,
    fresh,
    { before: mainBefore, after: mainAfter },
    { before: base, after: head },
  );
  const byId = new Map(refocused.map((r) => [r.id, r]));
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
): Promise<ImpactRuleStatus | null> {
  const { records, models } = core;
  const cr = records.cr(crId);
  const workspace = records.workspace(cr.workspace_id);
  const limit = workspace.impact_bps;
  if (!limit || !workspace.impact_approver) return null;
  const approver = records.user(workspace.impact_approver);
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
    if (plan.result) {
      const mainModel = await models.get('xlsx', plan.main.blob);
      rows.push(
        ...(await outputImpact(core, cr.file_id, mainModel, asWorkbook(plan.result.model))),
      );
    }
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
): Promise<MergeBlockers & { rule: ImpactRuleStatus | null }> {
  const base = mergeBlockers(core, crId);
  const isOpen = core.records.cr(crId).status === 'open';
  const rule = isOpen ? await impactRule(core, crId, resolutions) : null;
  const blockers = [...base.blockers];
  if (rule && rule.triggered.length && !rule.satisfied) {
    const moves = rule.triggered.map((t) => `${t.label} ${t.deltaText}`).join(', ');
    blockers.push(
      `${moves} moves more than ${rule.bps} bps, so ${rule.approverName} (${rule.approverTitle}) must approve.`,
    );
  }
  return { ...base, blockers, rule };
}
