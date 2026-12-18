/**
 * The history of Main: naming and locking versions, "what changed since the
 * IC version", and "who last changed this cell or paragraph".
 */
import type { Anchor } from '../../engine';
import { modelRef } from '../work/model-ref';
import { HttpError } from '../errors';
import type { Blame } from '../../shared/api/files';
import type { MergedSince } from '../../shared/api/versions';
import type { Impact } from '../../shared/api/records';
import type { VersionRow } from '../db/tables/versions';
import { compareVersions, keysFor } from './comparisons';
import type { WorkflowCore } from './core';
import { outputImpact } from './key-outputs';

export interface ChangesSince {
  from: VersionRow;
  to: VersionRow;
  /** the diff and, for a document, both versions' models: JSON to send on as it is */
  diff: Uint8Array;
  /** documents only: a workbook is drawn a window at a time (sheet-window) */
  before?: Uint8Array;
  after?: Uint8Array;
  /** change requests merged after `from` */
  crs: MergedSince[];
  impact: Impact | null;
}

/**
 * Give a Main version a name and lock it ("IC version", "Sent to lender 12 Nov").
 * Versions are immutable anyway; a lock makes the name permanent and lists the
 * version as a reference point for "what changed since".
 */
export function lockVersion(
  core: WorkflowCore,
  versionId: number,
  name: string,
  actor: string,
): VersionRow {
  const { db, records } = core;
  const v = records.version(versionId);
  if (v.draftId) throw new HttpError('invalid_request', 'Only versions on Main can be locked.');
  if (v.locked)
    throw new HttpError('conflict', `Version ${v.number} is already locked as “${v.tag}”.`, {
      reason: 'already_exists',
    });
  const tag = name.trim();
  if (!tag)
    throw new HttpError('invalid_request', 'Give the locked version a name, e.g. “IC version”.');
  if (db.versions.lockedNameTaken(v.fileId, tag))
    throw new HttpError('conflict', `Another version of this file is already locked as “${tag}”.`, {
      reason: 'already_exists',
    });
  db.versions.lock(versionId, tag, actor);
  const file = records.file(v.fileId);
  records.event(
    'version.locked',
    actor,
    { workspace: file.workspaceId, file: file.id },
    { versionId, number: v.number, tag },
  );
  return records.version(versionId);
}

/** Name (or, with an empty tag, unname) a Main version without locking it. */
export function tagVersion(
  core: WorkflowCore,
  versionId: number,
  tag: string,
  actor: string,
): void {
  const { db, records } = core;
  const v = records.version(versionId);
  if (v.draftId)
    throw new HttpError('invalid_request', 'Only versions on Main can be marked as a release.');
  if (v.locked)
    throw new HttpError(
      'conflict',
      `Version ${v.number} is locked as “${v.tag}”; its name cannot be changed.`,
    );
  const name = tag.trim() || null;
  db.versions.setTag(versionId, name);
  const file = records.file(v.fileId);
  records.event(
    name ? 'version.tagged' : 'version.untagged',
    actor,
    { workspace: file.workspaceId, file: file.id },
    { versionId, number: v.number, tag: name },
  );
}

/** "What changed since <version>": the diff to Main now, the output impact, and the change requests merged in between. */
export async function changesSince(
  core: WorkflowCore,
  fileId: number,
  versionId: number,
): Promise<ChangesSince> {
  const { db, records } = core;
  const file = records.file(fileId);
  const from = records.versionOf(fileId, versionId, true);
  const to = records.version(file.mainVersionId);
  const whole = file.kind === 'docx';
  const [before, after, found] = await Promise.all([
    whole ? core.results.of('modelJson', { kind: file.kind, blob: modelRef(from) }) : undefined,
    whole ? core.results.of('modelJson', { kind: file.kind, blob: modelRef(to) }) : undefined,
    compareVersions(core, from.id, to.id),
  ]);
  const rows = await outputImpact(core, file.id, { blob: modelRef(from) }, { blob: modelRef(to) });
  const crs = db.versions.mergedAfter(fileId, from.number);
  const impact: Impact | null = rows.length
    ? {
        mode: 'since',
        from: from.tag ? `${from.tag} (v${from.number})` : `Main v${from.number}`,
        to: `Main now (v${to.number})`,
        rows,
        note: null,
      }
    : null;
  return {
    from,
    to,
    diff: found.json,
    ...(before && after ? { before, after } : {}),
    crs,
    impact,
  };
}

/**
 * "Who last changed this cell or paragraph, and in which change request?"
 * Walks Main's versions from newest to oldest, following the anchor back
 * through inserted and deleted rows, until a version changed it.
 */
export async function blame(
  core: WorkflowCore,
  fileId: number,
  anchor: Anchor,
): Promise<Blame | null> {
  const file = core.records.file(fileId);
  const versions = core.db.versions.mainOf(fileId);
  const blobs = versions.map((v) => modelRef(v));
  const index = await core.results.of('blame', {
    kind: file.kind,
    blobs,
    anchor,
    ...keysFor(core.db, fileId),
  });
  const found = index === null ? undefined : versions[index];
  return found ? blameResult(core, found) : null;
}

function blameResult(core: WorkflowCore, v: VersionRow): Blame {
  const { records } = core;
  const cr = v.changeRequestId ? records.cr(v.changeRequestId) : null;
  const author = records.user(cr ? cr.authorId : v.authorId);
  return {
    version: { id: v.id, number: v.number, createdAt: v.createdAt, message: v.message },
    cr: cr && { id: cr.id, number: cr.number, title: cr.title },
    author,
  };
}
