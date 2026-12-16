/**
 * Whether a change request may be merged: approvals, requested changes,
 * checks, and the workspace's impact rule (a large enough move in a
 * percentage key output needs a named approver). Also what the change does
 * to the key outputs, since the impact rule is judged on that.
 */
import type { OutputImpact, Resolutions } from '../../engine';
import { modelRef } from '../work/model-ref';
import { decisionsToken, type ImpactRule } from '../../shared/api/change-requests';
import type { Impact, Refusal } from '../../shared/api/records';
import type { MergeRow } from '../db/tables/merges';
import { plural, sentence } from '../text';
import { approvalsOf, approvedBy } from './approvals';
import { expectedChecks, latestChecks } from './checks';
import { explainNotRun, staleBlocker, staleCells, staleReason, staleSummary } from './stale-cells';
import type { WorkflowCore } from './core';
import { keyOutputs, outputImpact } from './key-outputs';
import { computeMerge, type MergePlan, mergeChecks, plannedSelfCheck } from './merge-plan';
import { inTime, STILL_RUNNING } from './in-time';
import { selfCheckRefusal } from './refusals';
import { HttpError } from '../errors';
import type { ErrorCode } from '../../shared/api/common';
import { asRequest, currentRequest } from '../work/request-context';

/** What kind of thing stops a merge: said in the audit, which never carries the sentences. */
export type BlockerKind =
  | 'request_closed'
  | 'approvals'
  | 'changes_requested'
  | 'checks_not_run_yet'
  | 'checks_running'
  | 'checks_failed'
  | 'stale_cells'
  | 'check_not_run'
  | 'required_checks'
  | 'merged_check_failed'
  | 'merged_check_not_run'
  | 'self_check_failed'
  | 'checking_merged_file'
  | 'merged_file_unchecked'
  | 'merge_refused'
  | 'impact_rule';

/** One reason a merge is not allowed yet: its kind, and the sentence for the page. */
interface Said {
  kind: BlockerKind;
  text: string;
}

export interface MergeBlockers {
  /** every reason the merge is not allowed yet, as sentences for the page */
  blockers: string[];
  /** the kind of each, in the same order */
  kinds: BlockerKind[];
  approvals: number;
  required: number;
}

/** Approvals, requested changes and checks. The impact rule is added by `allBlockers`. */
export function mergeBlockers(core: WorkflowCore, crId: number): MergeBlockers {
  const { records } = core;
  const cr = records.cr(crId);
  const workspace = records.workspace(cr.workspaceId);
  const draft = records.draft(cr.draftId);
  const said: Said[] = [];
  const add = (kind: BlockerKind, text: string): void => {
    said.push({ kind, text });
  };
  if (cr.status !== 'open')
    add(
      'request_closed',
      cr.status === 'merged' ? 'Already merged.' : 'This change request is closed.',
    );
  const latest = [...approvalsOf(core, crId).values()];
  const approvals = latest.filter((a) => a.counts).length;
  const missing = workspace.requiredApprovals - approvals;
  if (missing > 0)
    add(
      'approvals',
      missing === 1
        ? 'Needs 1 more approval from someone who did not write this change.'
        : `Needs ${missing} more approvals from people who did not write this change.`,
    );
  const changesRequested = latest
    .map((a) => a.review)
    .filter((r) => r.state === 'changes_requested' && !r.dismissed);
  if (changesRequested.length)
    add(
      'changes_requested',
      `${changesRequested.map((r) => records.user(r.userId).name).join(', ')} requested changes.`,
    );
  if (workspace.requireChecks) {
    // the built-in checks; reported ones count only when required by name, below
    const checks = latestChecks(core, crId, draft.headVersionId).filter(
      (c) => c.source === 'built-in',
    );
    if (!checks.length) add('checks_not_run_yet', 'Checks have not run yet.');
    if (checks.some((c) => c.status === 'running'))
      add('checks_running', 'Checks are still running.');
    const failed = checks.filter((c) => c.status === 'failed');
    if (failed.length)
      add(
        'checks_failed',
        `${plural(failed.length, 'check')} failed: ${failed.map((c) => c.name).join(', ')}.`,
      );
    // a check that did not run has not passed. When formulas the app could not recalculate are
    // why, one blocker says so and what fixes it: a copy saved by Excel, not turning the rule off
    const stale = staleCells(
      records.version(draft.baseVersionId),
      records.version(draft.headVersionId),
    );
    const notRun = checks.filter((c) => c.status === 'not-run');
    const forStale = stale ? notRun.filter((c) => c.summary === staleSummary(stale)) : [];
    if (stale && forStale.length) add('stale_cells', staleBlocker(stale, forStale.length));
    for (const check of notRun.filter((c) => !forStale.includes(c)))
      add(
        'check_not_run',
        `The check “${check.name}” did not run. ${sentence(check.summary)}`.trimEnd(),
      );
  }
  const expected = expectedChecks(core, crId);
  if (expected.length)
    add(
      'required_checks',
      `${plural(expected.length, 'required check')} not passed yet: ${expected.join(', ')}.`,
    );
  return { ...spoken(said), approvals, required: workspace.requiredApprovals };
}

/** Sentences and kinds, from what was said. */
function spoken(said: readonly Said[]): Pick<MergeBlockers, 'blockers' | 'kinds'> {
  return { blockers: said.map((b) => b.text), kinds: said.map((b) => b.kind) };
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
  /** for a read: the merge cannot be worked out, so the draft's own changes are shown */
  refused?: Refusal,
  /** a page's merge, worked out once for all it says (of these decisions): never merged again */
  plan?: MergePlan,
): Promise<Impact | null> {
  const { records } = core;
  const cr = records.cr(crId);
  const file = records.file(cr.fileId);
  if (file.kind !== 'xlsx' || !keyOutputs(core, file.id).length) return null;
  if (cr.status === 'merged') {
    const recorded = core.db.merges.succeeded(crId);
    if (recorded?.impact) return backfillDrivers(core, recorded, JSON.parse(recorded.impact));
  }
  if (refused) return draftImpact(core, crId);
  const merge = plan ?? (await computeMerge(core, crId, resolutions));
  const base = { blob: modelRef(merge.base) };
  const head = { blob: modelRef(merge.head) };
  if (!merge.key) {
    return {
      mode: 'merge',
      from: `Main v${merge.main.number}`,
      to: 'after merging',
      rows: await outputImpact(core, file.id, base, head),
      note: null,
    };
  }
  if (merge.unresolved.length === 0) {
    // drivers point into the draft's own versions, which the Changes view shows
    const rows = await outputImpact(
      core,
      file.id,
      { blob: modelRef(merge.main) },
      { merge: merge.key },
      { before: base, after: head },
    );
    return {
      mode: 'merge',
      from: `Main v${merge.main.number}`,
      to: 'after merging',
      rows,
      note: null,
    };
  }
  return {
    mode: 'draft',
    from: `Starting point (Main v${merge.base.number})`,
    to: 'this draft',
    rows: await outputImpact(core, file.id, base, head),
    note: `Main has changed since this draft started and ${plural(merge.unresolved.length, 'conflict')} still need a decision, so these are the draft's own changes; the resolution screen shows the outputs after merging.`,
  };
}

/**
 * Starting point -> draft, for a request whose merge cannot be worked out:
 * comparing the draft is within the limits on files, merging may not be.
 */
async function draftImpact(core: WorkflowCore, crId: number): Promise<Impact> {
  const { records } = core;
  const cr = records.cr(crId);
  const draft = records.draft(cr.draftId);
  const base = records.version(draft.baseVersionId);
  const head = records.version(draft.headVersionId);
  return {
    mode: 'draft',
    from: `Starting point (Main v${base.number})`,
    to: 'this draft',
    rows: await outputImpact(core, cr.fileId, { blob: modelRef(base) }, { blob: modelRef(head) }),
    note: "The merge with Main could not be worked out, so these are the draft's own changes.",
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
  const at = (versionId: number) => ({ blob: modelRef(records.version(versionId)) });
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
  /** for a read: the merge cannot be worked out, so the rule is judged on the draft's own changes */
  refused?: Refusal,
  /** a page's merge, worked out once for all it says (of these decisions): never merged again */
  plan?: MergePlan,
): Promise<ImpactRule | null> {
  const { records } = core;
  const cr = records.cr(crId);
  const workspace = records.workspace(cr.workspaceId);
  const limit = workspace.impactBps;
  if (!limit || !workspace.impactApprover) return null;
  const approver = records.user(workspace.impactApprover);
  const impact = await crImpact(core, crId, resolutions, refused, plan);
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
  if (impact.mode === 'draft' && !refused) {
    // conflicts undecided: also look at the merge with Main's values kept, and take the larger move
    const merge = plan ?? (await computeMerge(core, crId, resolutions));
    if (merge.key)
      rows.push(
        ...(await outputImpact(
          core,
          cr.fileId,
          { blob: modelRef(merge.main) },
          { merge: merge.key },
        )),
      );
  }
  const largest = new Map<number, { row: OutputImpact; bps: number }>();
  for (const row of rows) {
    if (row.kind !== 'percent' || row.bps === null || Math.abs(row.bps) <= limit) continue;
    const previous = largest.get(row.id);
    if (!previous || Math.abs(row.bps) > Math.abs(previous.bps))
      largest.set(row.id, { row, bps: row.bps });
  }
  const satisfied = approvedBy(core, crId, approver.id);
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
  /** a page's deadline (a moment, in ms): past it, the merged file is said to be still in checking */
  until?: number,
  /** for a read: why the merge cannot be worked out, said first; nothing that needs it is asked */
  refused?: Refusal,
  /** a page's merge, worked out once for all it says (of these decisions): never merged again */
  plan?: MergePlan,
): Promise<MergeBlockers & { rule: ImpactRule | null; checkingMergedFile: boolean }> {
  const base = mergeBlockers(core, crId);
  const isOpen = core.records.cr(crId).status === 'open';
  const rule = isOpen ? await impactRule(core, crId, resolutions, refused, plan) : null;
  const said: Said[] = base.blockers.map((text, i) => ({ text, kind: base.kinds[i] }));
  if (refused && isOpen) said.unshift({ kind: 'merge_refused', text: refused.message });
  // the file the merge would write: written, read back, checked; slow at the cell limit
  const merged =
    isOpen && !refused
      ? await inTime(
          // a page's ask: the merged-file work of decisions it no longer shows is dropped
          until === undefined
            ? mergedFileBlockers(core, crId, resolutions, base.blockers, plan)
            : asNewestDecisions(core, crId, resolutions, () =>
                mergedFileBlockers(core, crId, resolutions, base.blockers, plan),
              ),
          until,
          core.log,
          'Checking the merged file',
        ).catch((error: unknown): Said[] => {
          // what the asker got wrong (a decision the conflict does not offer) is still refused
          if (error instanceof HttpError && !SERVER_SIDE.has(error.code)) throw error;
          // a worker stopped in it, or it failed: not a pass. Said, so the page still answers; the
          // next ask checks again, since nothing failed is kept
          core.log.warn('Checking the merged file failed', {
            error: error instanceof Error ? error.message : String(error),
          });
          // the server's own words first, when it refused (a file too large to work on, a busy server)
          const why = error instanceof HttpError ? `${error.message} ` : '';
          return [{ kind: 'merged_file_unchecked', text: `${why}${MERGED_FILE_UNCHECKED}` }];
        })
      : [];
  const checkingMergedFile = merged === STILL_RUNNING;
  said.push(
    ...(checkingMergedFile
      ? [{ kind: 'checking_merged_file' as const, text: CHECKING_MERGED_FILE }]
      : merged),
  );
  if (rule && rule.triggered.length && !rule.satisfied) {
    const moves = rule.triggered.map((t) => `${t.label} ${t.deltaText}`).join(', ');
    said.push({
      kind: 'impact_rule',
      text: `${moves} moves more than ${rule.bps} bps, so ${rule.approverName} (${rule.approverTitle}) must approve.`,
    });
  }
  return { ...base, ...spoken(said), rule, checkingMergedFile };
}

/**
 * How long the change request page and the merge preview wait for the
 * merged file, from when they were asked: well inside the web app's 30
 * seconds for a page, with the work before it (the merge itself, the
 * impact) cold at the cell limit.
 */
export const ANSWER_WITHIN_MS = 10_000;

/**
 * The decisions each person last asked about, on each change request's page, and what drops
 * that person's older ones' work: keyed by request and person, so two people deciding at once
 * never cancel each other's.
 */
const newest = new WeakMap<
  WorkflowCore,
  Map<string, { decisions: string; superseded: AbortController }>
>();

/**
 * Run a page's merged-file work as the newest set of decisions its person
 * asked about for its change request. Asked by them about another set, the
 * work for this one is dropped (unless someone else, such as a merge, still
 * waits for it), so someone flipping through decisions after the answer
 * leaves one run going, not one for each; someone else deciding at the same
 * time drops nothing of theirs. The page's own ask (no decisions) neither drops nor is dropped:
 * the page and its merge box ask again side by side while the file is
 * checked, and must not undo each other. Outside a request the work just runs.
 */
function asNewestDecisions<T>(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions,
  work: () => Promise<T>,
): Promise<T> {
  const request = currentRequest();
  if (!request || !Object.keys(resolutions).length) return work();
  let byRequest = newest.get(core);
  if (!byRequest) {
    byRequest = new Map();
    newest.set(core, byRequest);
  }
  const decisions = decisionsToken(resolutions);
  // one person's newer decisions drop their own older ones' work, never someone else's
  const asked = `${crId}:${request.person()}`;
  let latest = byRequest.get(asked);
  if (latest?.decisions !== decisions) {
    latest?.superseded.abort();
    latest = { decisions, superseded: new AbortController() };
    byRequest.set(asked, latest);
  }
  const { superseded } = latest;
  const done = (): void => {
    if (byRequest.get(asked)?.superseded === superseded) byRequest.delete(asked);
  };
  const running = asRequest(
    { ...request, signal: AbortSignal.any([request.signal, superseded.signal]) },
    work,
  );
  running.then(done, done);
  return running;
}

/** Refusals that are the server's, not the asker's: said as a blocker rather than answered as an error. */
const SERVER_SIDE: ReadonlySet<ErrorCode> = new Set([
  'too_large',
  'timed_out',
  'unavailable',
  'rate_limited',
]);

/** Said when checking the merged file failed (a worker stopped in it); asking again checks again. */
export const MERGED_FILE_UNCHECKED =
  'The merged file could not be checked, so merging waits. Ask again to check it again.';

/** Said while the merged file is still being checked; merging waits for it. */
export const CHECKING_MERGED_FILE =
  'Checking the merged file. Merging waits until this check is done.';

/**
 * What stops the merge in the file it would write: the merge-time checks,
 * where checks are required, and the self-check (a merge it fails is
 * refused, so it is said before anyone clicks).
 */
async function mergedFileBlockers(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions,
  said: readonly string[],
  plan?: MergePlan,
): Promise<Said[]> {
  const blockers: Said[] = [];
  const cr = core.records.cr(crId);
  const workspace = core.records.workspace(cr.workspaceId);
  if (workspace.requireChecks) {
    const draft = core.records.draft(cr.draftId);
    const stale = staleCells(
      core.records.version(draft.baseVersionId),
      core.records.version(draft.headVersionId),
    );
    const merged = await mergeChecks(core, crId, resolutions, plan);
    // the same cells stop the checks on the merged file: said once, above, when it is
    const forStale = merged.filter(
      (c) => c.status === 'not-run' && explainNotRun(c, stale) !== c.summary,
    );
    if (stale && forStale.length) {
      if (!said.some((b) => b.endsWith(staleReason(stale))))
        blockers.push({ kind: 'stale_cells', text: staleBlocker(stale, forStale.length) });
    }
    for (const check of merged) {
      if (check.status === 'failed')
        blockers.push({
          kind: 'merged_check_failed',
          text: `The check “${check.name}” failed when merged: ${sentence(check.summary)}`,
        });
      if (check.status === 'not-run' && !forStale.includes(check))
        blockers.push({
          kind: 'merged_check_not_run',
          text: `The check “${check.name}” did not run when merged. ${sentence(check.summary)}`.trimEnd(),
        });
    }
  }
  const checked = await plannedSelfCheck(core, crId, resolutions, plan);
  if (checked && !checked.ok)
    blockers.push({
      kind: 'self_check_failed',
      text: selfCheckRefusal(checked, core.records.file(cr.fileId).kind),
    });
  return blockers;
}
