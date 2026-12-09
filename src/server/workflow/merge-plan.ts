/**
 * Planning a merge without committing it: the three-way merge of a change
 * request's draft into Main, the file it would write, and the formula
 * interactions between the two sides. Every result is cached by the content
 * hashes involved, so the change request page, the merge preview and the
 * merge itself compute each one once.
 */
import {
  type AnyModel,
  cone,
  dependents,
  type EngineMergeResult,
  engineFor,
  type Interaction,
  type MergeConflict,
  posKey,
  type Resolutions,
  type WriteOutcome,
} from '../../engine';
import type { VersionRow } from '../rows';
import type { WorkflowCore } from './core';
import { keyOutputs, locateOutput } from './key-outputs';
import { asWorkbook } from './model-cache';

export interface MergePlan {
  /** false when Main has not changed since the draft started: merging is then a copy */
  mainMoved: boolean;
  base: VersionRow;
  main: VersionRow;
  head: VersionRow;
  conflicts: MergeConflict[];
  unresolved: MergeConflict[];
  stats: Record<string, number>;
  /** null when Main has not moved */
  result: EngineMergeResult<AnyModel> | null;
}

/** What the merge page warns about before merging. */
export interface Interactions {
  /** changes on one side that feed a cell the other side changed */
  pairs: Interaction[];
  /** key outputs fed by both sides' changes, so the merged number is one neither side has seen */
  sharedOutputs: string[];
}

export interface PlannedWriter {
  writer: 'copy' | WriteOutcome['writer'];
  notices: string[];
  reason?: string;
}

/** Three-way merge of the draft into Main, as a dry run. */
export async function computeMerge(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions = {},
): Promise<MergePlan> {
  const { records, models } = core;
  const cr = records.cr(crId);
  const draft = records.draft(cr.draft_id);
  const file = records.file(cr.file_id);
  const base = records.version(draft.base_version_id);
  const main = records.version(file.main_version_id);
  const head = records.version(draft.head_version_id);
  const mainMoved = main.id !== base.id;
  if (!mainMoved) {
    return { mainMoved, base, main, head, conflicts: [], unresolved: [], stats: {}, result: null };
  }
  const [baseModel, mainModel, headModel] = await Promise.all([
    models.get(file.kind, base.blob),
    models.get(file.kind, main.blob),
    models.get(file.kind, head.blob),
  ]);
  const key = `merge:${base.blob}:${main.blob}:${head.blob}:${JSON.stringify(resolutions)}`;
  const result = models.memoize(key, () =>
    engineFor(file.kind).merge(baseModel, mainModel, headModel, resolutions),
  );
  return {
    mainMoved,
    base,
    main,
    head,
    conflicts: result.conflicts,
    unresolved: result.unresolved,
    stats: result.stats,
    result,
  };
}

/** Write the merged file for a plan whose conflicts are all decided. */
export function writeMerge(
  core: WorkflowCore,
  plan: MergePlan & { result: EngineMergeResult<AnyModel> },
): Promise<WriteOutcome> {
  const decisions = JSON.stringify(plan.conflicts.map((c) => [c.id, c.resolution]));
  const key = `write:${plan.base.blob}:${plan.main.blob}:${plan.head.blob}:${decisions}`;
  return core.models.memoizeResult(key, async () => {
    const [base, main, branch] = await Promise.all([
      core.storage.get(plan.base.blob),
      core.storage.get(plan.main.blob),
      core.storage.get(plan.head.blob),
    ]);
    return plan.result.write({ base, main, branch });
  });
}

/** Which writer a merge would use, and any warning to show before merging; null while conflicts are undecided. */
export async function plannedWriter(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions = {},
): Promise<PlannedWriter | null> {
  const plan = await computeMerge(core, crId, resolutions);
  if (!plan.result) return { writer: 'copy', notices: [] };
  if (plan.unresolved.length) return null;
  const out = await writeMerge(core, { ...plan, result: plan.result });
  return { writer: out.writer, notices: out.notices, reason: out.reason };
}

/**
 * Non-blocking warning for workbooks: changes that do not overlap but
 * interact through formulas, and key outputs that both sides' changes feed.
 */
export async function interactions(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions = {},
): Promise<Interactions | null> {
  const plan = await computeMerge(core, crId, resolutions);
  const result = plan.result;
  if (!result?.interactions || !result.changedBy) return null;
  const findPairs = result.interactions;
  const changedBy = result.changedBy;
  const fileId = core.records.cr(crId).file_id;
  const key = `inter:${plan.base.blob}:${plan.main.blob}:${plan.head.blob}:${JSON.stringify(resolutions)}`;
  return core.models.memoize(key, async () => {
    const pairs = findPairs();
    const merged = asWorkbook(result.model);
    const deps = dependents(merged);
    const fedByMain = cone(deps, changedBy.main);
    const fedByBranch = cone(deps, changedBy.branch);
    const sharedOutputs: string[] = [];
    for (const o of keyOutputs(core, fileId)) {
      const mapped = await locateOutput(core, o, merged);
      if (!mapped) continue;
      const cell = posKey({ sheet: mapped.sheet, r: mapped.r, c: mapped.c });
      if (fedByMain.has(cell) && fedByBranch.has(cell)) sharedOutputs.push(o.label);
    }
    if (!pairs.length && !sharedOutputs.length) return null;
    return { pairs, sharedOutputs };
  });
}
