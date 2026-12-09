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
import type { VersionRow } from '../rows';
import { plural } from '../text';
import { compareVersions } from './comparisons';
import type { WorkflowCore } from './core';
import { type ImpactReport, keyOutputs, outputImpact, reanchorOutputs } from './key-outputs';
import { computeMerge, interactions, type MergePlan, writeMerge } from './merge-plan';
import { allBlockers } from './merge-rules';
import { asWorkbook } from './model-cache';

/** How many self-check discrepancies the event log keeps; the merge record keeps all of them. */
const LOGGED_RESIDUE = 20;

type Writer = 'copy' | 'patch' | 'rebuild';

interface WrittenMerge {
  buf: Buffer;
  writer: Writer;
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
      buf: await core.storage.get(plan.head.blob),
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
  const { db, records, models, storage } = core;
  const cr = records.cr(crId);
  const { blockers } = await allBlockers(core, crId, resolutions);
  if (blockers.length) throw new HttpError(409, blockers.join(' '), { blockers });
  const plan = await computeMerge(core, crId, resolutions);
  if (plan.unresolved.length)
    throw new HttpError(
      409,
      `${plural(plan.unresolved.length, 'conflict')} still need a decision.`,
      { conflicts: plan.unresolved },
    );
  const file = records.file(cr.file_id);
  const draft = records.draft(cr.draft_id);
  const { buf, writer, notices, check } = await writeAndCheck(core, plan, file.kind);
  const blob = await storage.put(buf);

  let impact: ImpactReport | null = null;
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
  const recordMerge = (ok: boolean, versionId: number | null): void => {
    db.run(
      `INSERT INTO merges (cr_id, base_version_id, main_version_id, draft_version_id, merged_version_id, merged_by, created_at, ok, decisions, self_check, writer, notices, impact)
       VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)`,
      crId,
      plan.base.id,
      plan.main.id,
      plan.head.id,
      versionId,
      actor,
      db.now(),
      ok ? 1 : 0,
      JSON.stringify(decisions),
      JSON.stringify(check),
      writer,
      JSON.stringify(notices),
      impact ? JSON.stringify(impact) : null,
    );
  };
  const scope = { workspace: file.workspace_id, file: file.id, cr: crId };

  if (!check.ok) {
    recordMerge(false, null);
    records.event('cr.merge_check_failed', actor, scope, {
      residue: check.residue.slice(0, LOGGED_RESIDUE),
      writer,
    });
    throw new HttpError(
      409,
      `The merged file did not pass its self-check, so Main was not changed: ${check.residue[0]}`,
      { residue: check.residue },
    );
  }

  const found = file.kind === 'xlsx' ? await interactions(core, crId, resolutions) : null;
  const number = db.scalar(
    'SELECT COALESCE(MAX(number),0)+1 AS n FROM versions WHERE file_id = ? AND draft_id IS NULL',
    file.id,
  );
  const versionId = db.tx(() => {
    const { id } = db.run(
      `INSERT INTO versions (file_id, draft_id, number, blob, size, parent_id, merge_parent_id, message, author_id, created_at, change_request_id, source, write_mode, notices)
       VALUES (?, NULL, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'merge', ?, ?)`,
      file.id,
      number,
      blob,
      buf.length,
      plan.main.id,
      plan.head.id,
      `Merged change request #${cr.number}: ${cr.title}`,
      actor,
      db.now(),
      cr.id,
      writer,
      JSON.stringify(notices),
    );
    db.run('UPDATE files SET main_version_id = ? WHERE id = ?', id, file.id);
    db.run(
      "UPDATE change_requests SET status = 'merged', merged_at = ?, merged_by = ?, merge_version_id = ?, updated_at = ? WHERE id = ?",
      db.now(),
      actor,
      id,
      db.now(),
      crId,
    );
    db.run("UPDATE drafts SET status = 'merged' WHERE id = ?", draft.id);
    recordMerge(true, id);
    records.event('cr.merge_verified', null, scope, {
      confirmed: check.confirmed,
      writer,
      note: check.note ?? null,
      notices,
    });
    if (found)
      db.run(
        'UPDATE merges SET interactions = ? WHERE cr_id = ? AND ok = 1 AND merged_version_id = ?',
        JSON.stringify(found),
        crId,
        id,
      );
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
