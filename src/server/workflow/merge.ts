/**
 * Merging a change request into Main. The merged file is written, read back
 * and compared with both sides (the self-check) before Main moves; a file
 * that fails the check is recorded as a refused attempt and Main is left as
 * it was.
 */
import {
  type AnyDiff,
  engineFor,
  type FileKind,
  type MergeConflict,
  type Resolutions,
  type SelfCheckResult,
} from '../../engine';
import { HttpError } from '../errors';
import type { Interactions } from '../../shared/api/change-requests';
import type { Impact } from '../../shared/api/records';
import type { MergeWriter } from '../db/tables/merges';
import type { VersionRow } from '../db/tables/versions';
import { plural } from '../text';
import { compareVersions } from './comparisons';
import type { WorkflowCore } from './core';
import { keyOutputs, outputImpact, reanchorOutputs } from './key-outputs';
import { computeMerge, interactions, type MergePlan, writeMerge } from './merge-plan';
import { allBlockers } from './merge-rules';
import { asWorkbook } from './model-cache';

/** How many self-check discrepancies the event log keeps; the merge record keeps all of them. */
const LOGGED_RESIDUE = 20;

interface WrittenMerge {
  buf: Buffer;
  writer: MergeWriter;
  notices: string[];
  check: SelfCheckResult & { note?: string };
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
  decidedBy: string;
}

/** How many changes a diff contains, counting each changed cell, row, column or paragraph once. */
function changeCount(diff: AnyDiff): number {
  if ('sheets' in diff) {
    const c = diff.counts;
    return (
      c.input +
      c.formula +
      c.rowsInserted +
      c.rowsDeleted +
      c.colsInserted +
      c.colsDeleted +
      c.format
    );
  }
  const c = diff.counts;
  return c.modified + c.inserted + c.deleted;
}

/** Produce the bytes of the merged file and check them. */
async function writeAndCheck(
  core: WorkflowCore,
  plan: MergePlan,
  kind: FileKind,
): Promise<WrittenMerge> {
  if (!plan.result) {
    // nothing new on Main: the merged file is the reviewed draft version, byte for byte
    const diff = await compareVersions(core, plan.base.id, plan.head.id);
    return {
      buf: await core.blobs.get(plan.head.blob),
      writer: 'copy',
      notices: [],
      check: {
        ok: true,
        confirmed: { fromMain: 0, fromDraft: changeCount(diff), decisions: 0 },
        residue: [],
        note: 'Main had not changed since the draft started, so the merged file is the reviewed draft version byte for byte.',
      },
    };
  }
  const out = await writeMerge(core, { ...plan, result: plan.result });
  // check the bytes that will be stored, not the in-memory merge result
  const written = await engineFor(kind).parse(out.buffer);
  return {
    buf: out.buffer,
    writer: out.writer,
    notices: out.notices,
    check: plan.result.selfCheck(written),
  };
}

export async function merge(
  core: WorkflowCore,
  crId: number,
  resolutions: Resolutions,
  actor: string,
): Promise<VersionRow> {
  const { db, records, models, blobs } = core;
  const cr = records.cr(crId);
  const { blockers } = await allBlockers(core, crId, resolutions);
  if (blockers.length) throw new HttpError('conflict', blockers.join(' '), { blockers });
  const plan = await computeMerge(core, crId, resolutions);
  if (plan.unresolved.length)
    throw new HttpError(
      'conflict',
      `${plural(plan.unresolved.length, 'conflict')} still need a decision.`,
      { conflicts: plan.unresolved },
    );
  const file = records.file(cr.file_id);
  const draft = records.draft(cr.draft_id);
  const { buf, writer, notices, check } = await writeAndCheck(core, plan, file.kind);
  const blob = await blobs.put(buf);

  let impact: Impact | null = null;
  if (file.kind === 'xlsx' && keyOutputs(core, file.id).length) {
    const mainModel = await models.get('xlsx', plan.main.blob);
    const mergedModel = await models.get('xlsx', blob);
    impact = {
      mode: 'merged',
      from: `Main v${plan.main.number}`,
      to: 'after merging',
      rows: await outputImpact(core, file.id, mainModel, asWorkbook(mergedModel)),
      note: null,
    };
  }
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
    decidedBy: actor,
  }));
  const recordMerge = (versionId: number | null, found: Interactions | null): void => {
    db.merges.insert({
      cr_id: crId,
      base_version_id: plan.base.id,
      main_version_id: plan.main.id,
      draft_version_id: plan.head.id,
      merged_version_id: versionId,
      merged_by: actor,
      ok: versionId === null ? 0 : 1,
      decisions: JSON.stringify(decisions),
      self_check: JSON.stringify(check),
      writer,
      notices: JSON.stringify(notices),
      impact: impact ? JSON.stringify(impact) : null,
      interactions: found ? JSON.stringify(found) : null,
    });
  };
  const scope = { workspace: file.workspace_id, file: file.id, cr: crId };

  if (!check.ok) {
    recordMerge(null, null);
    records.event('cr.merge_check_failed', actor, scope, {
      residue: check.residue.slice(0, LOGGED_RESIDUE),
      writer,
    });
    throw new HttpError(
      'conflict',
      `The merged file did not pass its self-check, so Main was not changed: ${check.residue[0]}`,
      { residue: check.residue },
    );
  }

  const found = file.kind === 'xlsx' ? await interactions(core, crId, resolutions) : null;
  const number = db.versions.nextMainNumber(file.id);
  const versionId = db.tx(() => {
    const id = db.versions.insert({
      file_id: file.id,
      draft_id: null,
      number,
      blob,
      size: buf.length,
      parent_id: plan.main.id,
      merge_parent_id: plan.head.id,
      message: `Merged change request #${cr.number}: ${cr.title}`,
      author_id: actor,
      change_request_id: cr.id,
      source: 'merge',
      write_mode: writer,
      notices: JSON.stringify(notices),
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
      resolutions: plan.conflicts.map((c) => ({
        id: c.id,
        sheet: c.sheet,
        location: c.location,
        label: c.label,
        choice: c.resolution,
      })),
    });
    return id;
  });
  if (file.kind === 'xlsx') await reanchorOutputs(core, file.id, versionId);
  return records.version(versionId);
}
