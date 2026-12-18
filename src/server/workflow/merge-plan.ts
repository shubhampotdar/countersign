/**
 * Planning a merge without committing it: the three-way merge of a change
 * request's draft into Main, the file it would write, and the formula
 * interactions between the two sides. Each is an engine task, cached by the
 * content hashes involved, so the change request page, the merge preview and
 * the merge itself compute each one once.
 */
import type { CombinedParagraph } from '../bounds';
import type { FileKind, MergeConflict, Resolutions, SelfCheckResult } from '../../engine';
import { modelRef } from '../work/model-ref';
import type { Interactions, MergeTimeCheck, WriterPlan } from '../../shared/api/change-requests';
import type { MergeStats } from '../../shared/api/engine';
import type { VersionRow } from '../db/tables/versions';
import { HttpError } from '../errors';
import { clipText } from '../bounds';
import { CONFLICTS_PAGE } from '../../shared/api/bounds';
import type { MergeKey } from '../work/tasks/context';
import { keysFor } from './comparisons';
import type { WorkflowCore } from './core';
import { outputSpecs } from './key-outputs';
import { boundNotCarried, type NotCarried, notCarriedOf } from '../not-carried';

export interface MergePlan {
  /** false when Main has not changed since the draft started: merging is then a copy */
  mainMoved: boolean;
  base: VersionRow;
  main: VersionRow;
  head: VersionRow;
  conflicts: MergeConflict[];
  unresolved: MergeConflict[];
  /** the engine's; null when Main has not moved, and merging is a copy of the draft */
  stats: MergeStats | null;
  /** what to know when a work budget made the merge coarser than usual (D14) */
  notices: string[];
  /** what names the merge for the engine tasks; null when Main has not moved */
  key: MergeKey | null;
  /** a document merge's: the paragraphs it combined, where they are in the merged file */
  combined?: CombinedParagraph[];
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
    return { ...versions, conflicts: [], unresolved: [], stats: null, notices: [], key: null };
  const key: MergeKey = {
    kind: file.kind,
    base: modelRef(base),
    main: modelRef(main),
    head: modelRef(head),
    resolutions,
    ...wordsApart(core, file),
    ...keysFor(core.db, file.id),
  };
  // decisions are checked against the conflicts as found without any (kept from the page),
  // so a refusal names each wrong one
  if (Object.keys(resolutions).length)
    refuseUnoffered(
      (await core.results.of('merge', { ...key, resolutions: {} })).conflicts,
      resolutions,
    );
  const merged = await core.results.of('merge', key);
  // undecided is the engine's "Main for now"; for the workflow it is undecided, whatever the kind
  const unresolved = merged.conflicts.filter((c) => c.resolution === undefined);
  return { ...versions, ...merged, unresolved, key };
}

/**
 * The workspace's choice for a merge of documents: `{ combineWords: false }` when it asks about
 * two edits to different sentences of one paragraph, nothing when it combines them (the engine's
 * default) or the file is a workbook.
 */
export function wordsApart(
  core: WorkflowCore,
  file: { kind: FileKind; workspaceId: number },
): { combineWords?: false } {
  if (file.kind !== 'docx') return {};
  return core.records.workspace(file.workspaceId).combineWords ? {} : { combineWords: false };
}

/**
 * Whether a planned merge combines edits to different sentences of one paragraph (true) or asks
 * about them (false), as it was worked out; null when the setting plays no part (a workbook, or
 * Main has not moved, so nothing is merged).
 */
export function combinesWords(plan: MergePlan, kind: FileKind): boolean | null {
  if (kind !== 'docx' || !plan.key) return null;
  return plan.key.combineWords !== false;
}

/**
 * Only an option a conflict offers is a decision, or typed text where the
 * conflict takes it. The engine refuses any other too, but without saying
 * which field: this names each. A decision for a conflict found only once
 * others are decided is left to the engine's refusal.
 */
export function refuseUnoffered(
  conflicts: readonly MergeConflict[],
  resolutions: Resolutions,
): void {
  const wrong = conflicts.filter(
    (c) => resolutions[c.id] !== undefined && !offered(c, resolutions[c.id]),
  );
  if (wrong.length)
    throw new HttpError(
      'invalid_request',
      'A conflict was given a decision it does not offer. Choose one of its options.',
      // a page of them, as every refusal that names conflicts, and how many there are
      {
        fields: wrong.slice(0, CONFLICTS_PAGE).map((c) => ({
          path: clipText(`resolutions.${c.id}`),
          message: `must be one of ${c.options.map((o) => o.key).join(', ')}${c.allowCustom ? ', or custom:<text>' : ''}`,
        })),
        fieldCount: wrong.length,
      },
    );
}

function offered(conflict: MergeConflict, decision: string): boolean {
  if (conflict.options.some((o) => o.key === decision)) return true;
  return conflict.allowCustom && decision.startsWith(CUSTOM_PREFIX);
}

/** A decision with this prefix carries text a person typed (the engine's convention). */
const CUSTOM_PREFIX = 'custom:';

/**
 * The merge-time checks ("Nothing is lost in writing") on Main and the file
 * this merge would write. None when Main has not moved, as the merged file is
 * then the draft's own, or while a conflict is undecided.
 */
export async function mergeChecks(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions = {},
  /** the merge already worked out for these decisions, if it is */
  planned?: MergePlan,
): Promise<MergeTimeCheck[]> {
  const plan = planned ?? (await computeMerge(core, crId, resolutions));
  if (!plan.key || plan.unresolved.length) return [];
  const { outcomes, crashed } = await core.results.of('mergeChecks', plan.key);
  for (const crash of crashed)
    core.log.error('A check crashed at merge time', { crId, check: crash.key, ...crash });
  return outcomes;
}

/**
 * The self-check of the file a merge would write; null when nothing is written
 * (Main has not moved: the draft's file becomes Main) or conflicts are undecided.
 */
export async function plannedSelfCheck(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions = {},
  /** the merge already worked out for these decisions, if it is */
  planned?: MergePlan,
): Promise<SelfCheckResult | null> {
  const plan = planned ?? (await computeMerge(core, crId, resolutions));
  if (!plan.key || plan.unresolved.length) return null;
  return core.results.of('selfCheck', plan.key);
}

/**
 * What the merge would not carry (the self-check's `notCarried`), to show
 * before merging; none when Main has not moved, as the merged file is then the
 * draft's own, and null while conflicts are undecided or the merged file has
 * not been checked (still running, or it failed): it starts no work of its own.
 */
export async function plannedNotCarried(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions = {},
): Promise<NotCarried | null> {
  return knownNotCarried(core, await computeMerge(core, crId, resolutions));
}

/**
 * The same, for a merge already worked out (a page's `plan`): from what is
 * known, never starting work, so a page read never merges again to fill it.
 * Bounded, with the engine's total of all it did not carry.
 */
export function knownNotCarried(core: WorkflowCore, plan: MergePlan): NotCarried | null {
  if (!plan.key) return boundNotCarried([]);
  if (plan.unresolved.length) return null;
  // what the blockers' own check found: never a second check, nor one older decisions' work keeps alive
  const known = core.results.known('selfCheck', plan.key);
  return known?.ok ? notCarriedOf(known.value) : null;
}

/** Which writer a merge would use, and any warning to show before merging; null while conflicts are undecided. */
export async function plannedWriter(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions = {},
): Promise<WriterPlan | null> {
  return writerOf(core, await computeMerge(core, crId, resolutions));
}

/** The same, for a merge already worked out (a page's `plan`): never a merge of its own. */
export async function writerOf(core: WorkflowCore, plan: MergePlan): Promise<WriterPlan | null> {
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
  return interactionsOf(core, crId, await computeMerge(core, crId, resolutions));
}

/** The same, for a merge already worked out (a page's `plan`): never a merge of its own. */
export async function interactionsOf(
  core: WorkflowCore,
  crId: number,
  plan: MergePlan,
): Promise<Interactions | null> {
  if (!plan.key || plan.key.kind !== 'xlsx') return null;
  const outputs = outputSpecs(core, core.records.cr(crId).fileId);
  // the merge names its keys; the outputs are followed between its versions by them too
  const keys = plan.key.rowKeys?.length ? { rowKeys: plan.key.rowKeys } : {};
  return core.results.of('interactions', { merge: plan.key, outputs, ...keys });
}
