/**
 * Planning a merge without committing it: the three-way merge of a change
 * request's draft into Main, the file it would write, and the formula
 * interactions between the two sides. Each is an engine task, cached by the
 * content hashes involved, so the change request page, the merge preview and
 * the merge itself compute each one once.
 */
import type { MergeConflict, Resolutions } from '../../engine';
import type { Interactions, WriterPlan } from '../../shared/api/change-requests';
import type { VersionRow } from '../db/tables/versions';
import type { MergeKey } from '../work/tasks/context';
import type { WorkflowCore } from './core';
import { outputSpecs } from './key-outputs';

export interface MergePlan {
  /** false when Main has not changed since the draft started: merging is then a copy */
  mainMoved: boolean;
  base: VersionRow;
  main: VersionRow;
  head: VersionRow;
  conflicts: MergeConflict[];
  unresolved: MergeConflict[];
  stats: Record<string, number>;
  /** what to know when a work budget made the merge coarser than usual (D14) */
  notices: string[];
  /** what names the merge for the engine tasks; null when Main has not moved */
  key: MergeKey | null;
}

/** Three-way merge of the draft into Main, as a dry run. */
export async function computeMerge(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions = {},
): Promise<MergePlan> {
  const { records } = core;
  const cr = records.cr(crId);
  const draft = records.draft(cr.draftId);
  const file = records.file(cr.fileId);
  const base = records.version(draft.baseVersionId);
  const main = records.version(file.mainVersionId);
  const head = records.version(draft.headVersionId);
  const mainMoved = main.id !== base.id;
  const versions = { mainMoved, base, main, head };
  if (!mainMoved)
    return { ...versions, conflicts: [], unresolved: [], stats: {}, notices: [], key: null };
  const key: MergeKey = {
    kind: file.kind,
    base: base.blob,
    main: main.blob,
    head: head.blob,
    resolutions,
  };
  return { ...versions, ...(await core.results.of('merge', key)), key };
}

/** Which writer a merge would use, and any warning to show before merging; null while conflicts are undecided. */
export async function plannedWriter(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions = {},
): Promise<WriterPlan | null> {
  const plan = await computeMerge(core, crId, resolutions);
  if (!plan.key) return { writer: 'copy', notices: [] };
  if (plan.unresolved.length) return null;
  return core.results.of('plannedWrite', plan.key);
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
  if (!plan.key || plan.key.kind !== 'xlsx') return null;
  const outputs = outputSpecs(core, core.records.cr(crId).fileId);
  return core.results.of('interactions', { merge: plan.key, outputs });
}
