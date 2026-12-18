/**
 * Merging a change request into Main. The merged file is written, read back
 * and compared with both sides (the self-check) before Main moves; a file
 * that fails the check is recorded as a refused attempt and Main is left as
 * it was.
 */
import { createHash } from 'node:crypto';
import { afterCommit, settle, stillAllowed } from '../work/request-context';
import { approvedBy, reviewVerdicts } from './approvals';
import { modelRef } from '../work/model-ref';
import type { Matching } from '../work/tasks/comparing';
import type { FileKind, MergeConflict, Resolutions, SelfCheckResult } from '../../engine';
import { HttpError } from '../errors';
import { CONFLICTS_PAGE, EVENT_ENTRIES_SHOWN } from '../../shared/api/bounds';
import { decisionsText, type Interactions } from '../../shared/api/change-requests';
import { clipText, shownConflict } from '../bounds';
import type { Impact } from '../../shared/api/records';
import type { MergeWriter } from '../db/tables/merges';
import type { VersionRow } from '../db/tables/versions';
import { plural } from '../text';
import { type Comparison, compareVersions, rowKeysInUse } from './comparisons';
import { type RowKey, rowKeysId } from '../../shared/api/files';
import type { WorkflowCore } from './core';
import { keyOutputs, outputImpact, reanchorOutputs } from './key-outputs';
import {
  combinesWords,
  computeMerge,
  interactions,
  mergeChecks,
  type MergePlan,
} from './merge-plan';
import { changedSinceShown } from './files';
import { allBlockers, mergeBlockers } from './merge-rules';
import { selfCheckRefusal } from './refusals';
import { storeNotCarried, withoutNotCarried } from '../not-carried';

function headMoved(): never {
  throw new HttpError(
    'conflict',
    'A new version was added to the draft while this merge was being prepared, so nothing was merged. It needs review before it can be merged.',
    { reason: 'head_moved' },
  );
}

function mainMoved(): never {
  throw new HttpError(
    'conflict',
    'Main has changed since this merge was prepared: another change was merged into this file. Look at the change request again and merge.',
    { reason: 'main_moved' },
  );
}

/** How many self-check discrepancies the event log keeps; the merge record keeps all of them. */
const LOGGED_RESIDUE = 20;

interface WrittenMerge {
  /** the stored merged file; null when it failed its self-check and was not stored */
  blob: string | null;
  size: number;
  writer: MergeWriter;
  notices: string[];
  /**
   * what the merged file does not hold: parts a rebuild dropped ("1 chart"), and
   * sentences naming draft changes the merge could not carry, whichever writer wrote it
   */
  lost: string[];
  /** cells written with their old value */
  notRecalculated: string[];
  check: SelfCheckResult & { note?: string };
  /** a workbook's: how its comparison matched rows (writeMerge says it, or the copy's own) */
  matched?: Matching;
}

/** A conflict decision as stored in the merge record and shown in the evidence pack. */
export interface MergeDecision {
  id: string;
  kind: MergeConflict['kind'];
  sheet: string;
  location: string;
  label?: string;
  description: string;
  base?: string;
  main?: string;
  branch?: string;
  choice?: string;
  /**
   * the chosen option's label, as the card showed it; absent for a typed value and from
   * decisions kept before labels were
   */
  choiceLabel?: string;
  decidedBy: string;
  /**
   * who decided, as they were named when they decided: evidence says what was true then, and a
   * rename later changes none of it (absent from decisions kept before it was frozen, migration 19)
   */
  decidedByName?: string;
  decidedByTitle?: string;
}

/** The label of the option a conflict was decided by, as the card showed it; none for a typed value. */
function labelOf(conflict: MergeConflict): { choiceLabel?: string } {
  const label = conflict.options.find((o) => o.key === conflict.resolution)?.label;
  return label === undefined ? {} : { choiceLabel: label };
}

/** How many changes a diff contains: each changed cell, row, column, paragraph or other item once. */
function changeCount(diff: Comparison): number {
  return diff.counts.changes;
}

/**
 * What the impact rule is judged on, apart from the files: the workspace's
 * limit and approver, and the file's key outputs. The rule is worked out
 * before the merge waits on the engine; if any of this changed meanwhile, the
 * answer it gave no longer stands.
 */
function impactBasis(core: WorkflowCore, crId: number): string {
  const cr = core.records.cr(crId);
  const { impactBps, impactApprover } = core.records.workspace(cr.workspaceId);
  return JSON.stringify([impactBps, impactApprover, keyOutputs(core, cr.fileId)]);
}

/** Write the merged file, check it, and store it if it passes. */
async function writeAndCheck(
  core: WorkflowCore,
  plan: MergePlan,
  kind: FileKind,
  /** the row keys the merge goes by, read once when it started */
  keys: readonly RowKey[],
): Promise<WrittenMerge> {
  if (!plan.key) {
    // nothing new on Main: the merged file is the reviewed draft version, byte for byte
    const diff = await compareVersions(core, plan.base.id, plan.head.id, keys);
    // how that comparison matched rows, for the record: no merge is made without it
    const matched =
      kind === 'xlsx'
        ? await core.results.of('rowMatching', {
            base: modelRef(plan.base),
            head: modelRef(plan.head),
            ...(keys.length ? { rowKeys: keys } : {}),
          })
        : undefined;
    return {
      ...(matched ? { matched } : {}),
      blob: plan.head.blob,
      size: plan.head.size,
      writer: 'copy',
      // the merged file is the draft's: what it could not represent, it cannot here
      notices: JSON.parse(plan.head.notices ?? '[]'),
      lost: [],
      notRecalculated: JSON.parse(plan.head.notRecalculated ?? '[]'),
      check: {
        ok: true,
        confirmed: { fromMain: 0, fromDraft: changeCount(diff), decisions: 0 },
        residue: [],
        note: 'Main had not changed since the draft started, so the merged file is the reviewed draft version byte for byte.',
      },
    };
  }
  // not cached: it stores the file, and a merge is written once
  return core.engine.run('writeMerge', plan.key);
}

export async function merge(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions,
  actor: string,
  /**
   * the versions of Main and of the draft the person was shown (the route
   * requires them): the merge is of those or of nothing. Without them, of
   * the newest when it starts.
   */
  shown?: { mainVersionId: number; draftVersionId: number; combineWords?: boolean | null },
): Promise<VersionRow> {
  const { db, records } = core;
  const cr = records.cr(crId);
  // what the merge is of, fixed now: whatever arrives while it is prepared is not merged (below)
  const startHead = shown?.draftVersionId ?? records.draft(cr.draftId).headVersionId;
  const startMain = shown?.mainVersionId ?? records.file(cr.fileId).mainVersionId;
  // a draft is merged once, whatever its requests say (a request no longer open says so itself)
  if (cr.status === 'open' && records.draft(cr.draftId).status !== 'active') draftNotActive();
  // what was shown is no longer so: nothing is worked out for a merge nobody looked at
  if (cr.status === 'open') {
    if (records.file(cr.fileId).mainVersionId !== startMain) mainMoved();
    if (records.draft(cr.draftId).headVersionId !== startHead) headMoved();
  }
  const basis = impactBasis(core, crId);
  // the row keys the merge goes by, read once: its comparisons, its record and its write all use
  // these, and a change to them before it is written refuses it (rowKeysChanged)
  const keys = rowKeysInUse(db, cr.fileId);
  const { blockers, kinds, rule } = await allBlockers(core, crId, resolutions);
  // the self-check's own refusal comes from writing, below, with its record and reason
  if (kinds.some((kind) => kind !== 'self_check_failed'))
    throw new HttpError(
      'conflict',
      blockers.join(' '),
      {
        blockers,
        // a closed or merged request is its own conflict, not a rule to meet
        reason: records.cr(crId).status === 'open' ? 'merge_blocked' : 'request_not_open',
      },
      { kinds },
    );
  const plan = await computeMerge(core, crId, resolutions);
  if (plan.head.id !== startHead) headMoved();
  if (plan.main.id !== startMain) mainMoved();
  const kind = records.file(cr.fileId).kind;
  // nor a merge worked out with another setting than the preview's: its decisions were of those conflicts
  if (shown?.combineWords !== undefined && combinesWords(plan, kind) !== shown.combineWords)
    wordsSettingChanged();
  if (plan.key && rowKeysId(plan.key.rowKeys) !== rowKeysId(keys)) rowKeysChanged();
  refuseGone(plan, resolutions);
  if (plan.unresolved.length)
    throw new HttpError(
      'conflict',
      `${plural(plan.unresolved.length, 'conflict')} still need a decision.`,
      {
        // a page of them, clipped, as the preview shows them: the preview pages through the rest
        conflicts: plan.unresolved.slice(0, CONFLICTS_PAGE).map(shownConflict),
        conflictCount: plan.unresolved.length,
        reason: 'unresolved_conflicts',
      },
    );
  const file = records.file(cr.fileId);
  const draft = records.draft(cr.draftId);
  const { blob, size, writer, notices, lost, check, ...written } = await writeAndCheck(
    core,
    plan,
    file.kind,
    keys,
  );
  // the writer's list, and the marks of Main and the draft the merged file still carries
  const notRecalculated =
    plan.key && blob
      ? await core.engine.run('marksOf', {
          kind: file.kind,
          blob,
          parents: [modelRef(plan.main), modelRef(plan.head)],
          written: written.notRecalculated,
        })
      : written.notRecalculated;
  // what the checks on the written file found, for the record (cached from the blockers above)
  const checkedAtMerge = await mergeChecks(core, crId, resolutions);

  let impact: Impact | null = null;
  if (blob && file.kind === 'xlsx' && keyOutputs(core, file.id).length) {
    impact = {
      mode: 'merged',
      from: `Main v${plan.main.number}`,
      to: 'after merging',
      rows: await outputImpact(
        core,
        file.id,
        { blob: modelRef(plan.main) },
        { blob: modelRef({ blob, notRecalculated: JSON.stringify(notRecalculated) }) },
      ),
      note: null,
    };
  }
  const decider = core.records.user(actor);
  const decisions: MergeDecision[] = plan.conflicts.map((c) => ({
    id: c.id,
    kind: c.kind,
    sheet: c.sheet,
    location: c.location,
    label: c.label,
    description: c.description,
    base: c.base?.text,
    main: c.main?.text,
    branch: c.branch?.text,
    choice: c.resolution,
    ...labelOf(c),
    decidedBy: actor,
    decidedByName: decider.name,
    decidedByTitle: decider.title,
  }));
  const matched = matchingKept(written.matched);
  const recordMerge = (versionId: number | null, found: Interactions | null): void => {
    db.merges.insert({
      crId,
      baseVersionId: plan.base.id,
      mainVersionId: plan.main.id,
      draftVersionId: plan.head.id,
      mergedVersionId: versionId,
      mergedBy: actor,
      ok: versionId !== null,
      decisions: JSON.stringify(decisions),
      // what it did not carry is kept once, in its own column, bounded
      selfCheck: JSON.stringify(withoutNotCarried(check)),
      writer,
      notices: JSON.stringify(notices),
      impact: impact ? JSON.stringify(impact) : null,
      interactions: found ? JSON.stringify(found) : null,
      lost: JSON.stringify(lost),
      notRecalculated: JSON.stringify(notRecalculated),
      // the self-check's: what a side changed that the merged file does not have
      notCarried: storeNotCarried(check),
      mergeChecks: JSON.stringify(checkedAtMerge),
      // which approvals counted, as they stood when the merge was made: the evidence keeps this
      approvals: versionId === null ? null : JSON.stringify(reviewVerdicts(core, crId)),
      // a document's: whether edits to different sentences of one paragraph were combined, as the
      // merge was made (its key); none when Main had not moved and nothing was combined
      combineWords: combinedWords(file, plan),
      // a workbook's: the sheets its comparison matched rows by a key, as the merge was made
      rowsMatchedByKey: matched.rowsMatchedByKey,
      // and how it matched each sheet's rows
      rowMatching: matched.rowMatching,
      // and the keys it went by, so its request is compared so after, whatever the file says
      rowKeys: file.kind === 'xlsx' ? JSON.stringify(keys) : null,
    });
  };
  const scope = { workspace: file.workspaceId, file: file.id, cr: crId };

  if (!check.ok || !blob) {
    recordMerge(null, null);
    records.event('cr.merge_check_failed', actor, scope, {
      residue: check.residue.slice(0, LOGGED_RESIDUE),
      ...(check.wayThrough ? { wayThrough: check.wayThrough } : {}),
      writer,
    });
    throw new HttpError(
      'conflict',
      selfCheckRefusal(check, file.kind),
      {
        // its first entries, clipped, and how many: the evidence pack has the merge's own
        residue: check.residue.slice(0, EVENT_ENTRIES_SHOWN).map(clipText),
        ...(check.residue.length > EVENT_ENTRIES_SHOWN
          ? { residueCount: check.residue.length }
          : {}),
        reason: 'self_check_failed',
      },
      { kinds: ['self_check_failed'] },
    );
  }

  const found = file.kind === 'xlsx' ? await interactions(core, crId, resolutions) : null;
  let number = 0;
  const versionId = db.immediate(() => {
    stillAllowed();
    // the merge was computed against the Main it saw: between then and now another merge into
    // this file, or of this change request, may have landed, and writing would undo it
    if (records.file(file.id).mainVersionId !== plan.main.id) mainMoved();
    // nor the workspace's setting changed while it was written: its conflicts were not these
    const planned = combinesWords(plan, file.kind);
    if (planned !== null && planned !== records.workspace(file.workspaceId).combineWords)
      wordsSettingChanged();
    // nor the file's row keys: the merge paired rows by the ones it started with
    if (rowKeysId(rowKeysInUse(db, file.id)) !== rowKeysId(keys)) rowKeysChanged();
    if (records.cr(crId).status !== 'open')
      throw new HttpError('conflict', 'This change request is no longer open.', {
        reason: 'request_not_open',
      });
    // nor a version added to the draft since: approvals are of what was reviewed
    if (records.draft(draft.id).headVersionId !== plan.head.id) headMoved();
    if (records.draft(draft.id).status !== 'active') draftNotActive();
    // and the rules again, as they stand now, approvals included
    const now = mergeBlockers(core, crId);
    // the impact rule cannot be worked out again here (engine work): changed since, it is not judged
    if (impactBasis(core, crId) !== basis) {
      now.blockers.push(
        'The impact rule or the key outputs changed while this merge was being prepared. Merge again to apply the rule as it is now.',
      );
      now.kinds.push('impact_rule');
    }
    if (rule?.applies && rule.triggered.length) {
      if (!approvedBy(core, crId, rule.approver)) {
        now.blockers.push(`Needs approval from ${rule.approverName} under the impact rule.`);
        now.kinds.push('impact_rule');
      }
    }
    if (now.blockers.length)
      throw new HttpError(
        'conflict',
        now.blockers.join(' '),
        { blockers: now.blockers, reason: 'merge_blocked' },
        { kinds: now.kinds },
      );
    number = db.versions.nextMainNumber(file.id);
    const id = db.versions.insert({
      fileId: file.id,
      draftId: null,
      number,
      blob,
      size,
      parentId: plan.main.id,
      mergeParentId: plan.head.id,
      message: `Merged change request #${cr.number}: ${cr.title}`,
      authorId: actor,
      changeRequestId: cr.id,
      source: 'merge',
      writeMode: writer,
      notices: JSON.stringify(notices),
      notRecalculated: JSON.stringify(notRecalculated),
    });
    db.files.setMainVersion(file.id, id);
    db.changeRequests.markMerged(crId, actor, id);
    db.drafts.setStatus(draft.id, 'merged');
    recordMerge(id, found);
    records.event('cr.merge_verified', null, scope, {
      confirmed: check.confirmed,
      writer,
      note: check.note ?? null,
      notices,
    });
    records.event('cr.merged', actor, scope, {
      versionId: id,
      number,
      mainMoved: plan.mainMoved,
      conflictsResolved: plan.conflicts.length,
      writer,
      // counts and a digest: each decision is kept once, with the merge (`decisions`)
      ...decisionsDigest(plan.conflicts),
    });
    // the answer, and its record, go with the merge
    settle(records.version(id));
    return id;
  });
  // the key outputs follow the merged version; if they cannot now, the next merge moves them,
  // and they are found from the version they are anchored on meanwhile
  if (file.kind === 'xlsx')
    await afterCommit(core.log, 'moving key outputs to the merged version', () =>
      reanchorOutputs(core, file.id, versionId),
    );
  return records.version(versionId);
}

function draftNotActive(): never {
  throw new HttpError('conflict', 'This draft has already been merged or closed.', {
    reason: 'draft_not_active',
  });
}

/**
 * What the merge's event says of its decisions: how many of each choice, and
 * the SHA-256 of their text (`decisionsText`), which names them without
 * holding them. The decisions themselves are kept once, with the merge.
 */
function decisionsDigest(conflicts: readonly MergeConflict[]): {
  choices?: Record<string, number>;
  decisionsDigest?: string;
} {
  if (!conflicts.length) return {};
  const choices: Record<string, number> = {};
  for (const c of conflicts) {
    // a typed value is counted as typed, never named
    const choice = c.resolution?.startsWith('custom:') ? 'custom' : (c.resolution ?? 'none');
    choices[choice] = (choices[choice] ?? 0) + 1;
  }
  const token = decisionsText(Object.fromEntries(conflicts.map((c) => [c.id, c.resolution ?? ''])));
  return { choices, decisionsDigest: createHash('sha256').update(token).digest('hex') };
}

/** 1 or 0 for a merge of documents (were edits to different sentences of a paragraph combined?), null for a workbook. */
function combinedWords(file: { kind: FileKind }, plan: MergePlan): number | null {
  const combined = combinesWords(plan, file.kind);
  return combined === null ? null : Number(combined);
}

function rowKeysChanged(): never {
  changedSinceShown('The file’s row keys');
}

function wordsSettingChanged(): never {
  changedSinceShown(
    'The workspace’s setting for combining edits to different sentences of a paragraph',
  );
}

/**
 * Each decision must be for a conflict this merge has: one for a conflict that went away (the
 * setting or the files changed since the preview) was made about something no longer there,
 * and merging past it would do what nobody decided. Refused, never dropped.
 */
function refuseGone(plan: MergePlan, resolutions: Resolutions): void {
  const present = new Set(plan.conflicts.map((c) => c.id));
  const gone = Object.keys(resolutions).filter((id) => !present.has(id));
  if (!gone.length) return;
  throw new HttpError(
    'conflict',
    `${plural(gone.length, 'decision')} ${gone.length === 1 ? 'is' : 'are'} for a conflict this merge no longer has, so nothing was merged. Look at the merge again and decide what it has now.`,
    {
      reason: 'changed_since_shown',
      fields: gone.slice(0, CONFLICTS_PAGE).map((id) => ({
        path: clipText(`resolutions.${id}`),
        message: 'is not a conflict of this merge',
      })),
      fieldCount: gone.length,
    },
  );
}

/**
 * How a workbook merge's comparison (the draft's starting point to its version reviewed) matched
 * each sheet's rows, and the sheets it matched by a key column, as the merge reported them: kept
 * with the merge as JSON, so its evidence says what that comparison did. Nulls for a document.
 */
function matchingKept(matched: Matching | undefined): {
  rowMatching: string | null;
  rowsMatchedByKey: string | null;
} {
  return {
    rowMatching: matched ? JSON.stringify(matched.rowMatching) : null,
    rowsMatchedByKey: matched?.rowsMatchedByKey?.length
      ? JSON.stringify(matched.rowsMatchedByKey)
      : null,
  };
}
