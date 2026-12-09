/**
 * The history of Main: naming and locking versions, "what changed since the
 * IC version", and "who last changed this cell or paragraph".
 */
import { type Anchor, type AnyDiff, type AnyModel, engineFor } from '../../engine';
import { HttpError } from '../errors';
import type { UserRow, VersionRow } from '../rows';
import { compareVersions } from './comparisons';
import type { WorkflowCore } from './core';
import { type ImpactReport, outputImpact } from './key-outputs';
import { asWorkbook } from './model-cache';

export interface ChangesSince {
  from: VersionRow;
  to: VersionRow;
  diff: AnyDiff;
  before: AnyModel;
  after: AnyModel;
  /** change requests merged after `from` */
  crs: Array<{
    version_number: number;
    merged_at: string;
    merged_by: string;
    id: number;
    number: number;
    title: string;
    author_id: string;
  }>;
  impact: ImpactReport | null;
}

export interface BlameResult {
  version: { id: number; number: number; created_at: string; message: string };
  cr: { id: number; number: number; title: string } | null;
  author: UserRow;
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
  if (v.draft_id) throw new HttpError(400, 'Only versions on Main can be locked.');
  if (v.locked) throw new HttpError(409, `Version ${v.number} is already locked as “${v.tag}”.`);
  const tag = name.trim();
  if (!tag) throw new HttpError(400, 'Give the locked version a name, e.g. “IC version”.');
  const taken = db.get(
    'SELECT id FROM versions WHERE file_id = ? AND locked = 1 AND lower(tag) = lower(?)',
    v.file_id,
    tag,
  );
  if (taken)
    throw new HttpError(409, `Another version of this file is already locked as “${tag}”.`);
  db.run(
    'UPDATE versions SET tag = ?, locked = 1, locked_by = ?, locked_at = ? WHERE id = ?',
    tag,
    actor,
    db.now(),
    versionId,
  );
  const file = records.file(v.file_id);
  records.event(
    'version.locked',
    actor,
    { workspace: file.workspace_id, file: file.id },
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
  if (v.draft_id) throw new HttpError(400, 'Only versions on Main can be marked as a release.');
  if (v.locked)
    throw new HttpError(
      409,
      `Version ${v.number} is locked as “${v.tag}”; its name cannot be changed.`,
    );
  const name = tag.trim() || null;
  db.run('UPDATE versions SET tag = ? WHERE id = ?', name, versionId);
  const file = records.file(v.file_id);
  records.event(
    name ? 'version.tagged' : 'version.untagged',
    actor,
    { workspace: file.workspace_id, file: file.id },
    { versionId, number: v.number, tag: name },
  );
}

/** "What changed since <version>": the diff to Main now, the output impact, and the change requests merged in between. */
export async function changesSince(
  core: WorkflowCore,
  fileId: number,
  versionId: number,
): Promise<ChangesSince> {
  const { db, records, models } = core;
  const file = records.file(fileId);
  const from = records.version(versionId);
  if (from.file_id !== fileId || from.draft_id)
    throw new HttpError(400, 'Pick a version of Main of this file.');
  const to = records.version(file.main_version_id);
  const [before, after] = await Promise.all([
    models.get(file.kind, from.blob),
    models.get(file.kind, to.blob),
  ]);
  const diff = await compareVersions(core, from.id, to.id);
  const rows =
    file.kind === 'xlsx'
      ? await outputImpact(core, file.id, asWorkbook(before), asWorkbook(after))
      : [];
  const crs = db.all<ChangesSince['crs'][number]>(
    `SELECT v.number AS version_number, v.created_at AS merged_at, v.author_id AS merged_by, c.id, c.number, c.title, c.author_id
       FROM versions v JOIN change_requests c ON c.id = v.change_request_id
       WHERE v.file_id = ? AND v.draft_id IS NULL AND v.number > ? ORDER BY v.number`,
    fileId,
    from.number,
  );
  const impact: ImpactReport | null = rows.length
    ? {
        mode: 'since',
        from: from.tag ? `${from.tag} (v${from.number})` : `Main v${from.number}`,
        to: `Main now (v${to.number})`,
        rows,
        note: null,
      }
    : null;
  return { from, to, diff, before, after, crs, impact };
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
): Promise<BlameResult | null> {
  const { db, records, models } = core;
  const file = records.file(fileId);
  const versions = db.all<VersionRow>(
    'SELECT * FROM versions WHERE file_id = ? AND draft_id IS NULL ORDER BY number DESC',
    fileId,
  );
  const engine = engineFor(file.kind);
  let current: Anchor | null = anchor;
  for (let i = 0; i < versions.length - 1 && current; i++) {
    const newer = versions[i];
    const older = versions[i + 1];
    const [olderModel, newerModel] = await Promise.all([
      models.get(file.kind, older.blob),
      models.get(file.kind, newer.blob),
    ]);
    const diff = models.memoize(`diff:${older.blob}:${newer.blob}`, () =>
      engine.diff(olderModel, newerModel),
    );
    if (changedAt(diff, current)) return blameResult(core, newer);
    current = previousAnchor(diff, current);
  }
  const oldest = versions.at(-1);
  return current && oldest ? blameResult(core, oldest) : null;
}

function blameResult(core: WorkflowCore, v: VersionRow): BlameResult {
  const { records } = core;
  const cr = v.change_request_id ? records.cr(v.change_request_id) : null;
  const author = records.user(cr ? cr.author_id : v.author_id);
  return {
    version: { id: v.id, number: v.number, created_at: v.created_at, message: v.message },
    cr: cr && { id: cr.id, number: cr.number, title: cr.title },
    author,
  };
}

/** Did this diff change what the anchor (in the newer version) points at? */
function changedAt(diff: AnyDiff, a: Anchor): boolean {
  if ('sheets' in diff) {
    const sheet = diff.sheets.find((s) => s.newName === a.sheet);
    if (!sheet) return false;
    if (sheet.status === 'added') return true;
    if (sheet.rows.some((e) => e.new === a.r && e.status === 'inserted')) return true;
    if (sheet.cols.some((e) => e.new === a.c && e.status === 'inserted')) return true;
    return sheet.changes.some((c) => c.newR === a.r && c.newC === a.c && c.type !== 'recalc');
  }
  const block = diff.blocks.find((b) => b.newIndex === a.block);
  return !!block && block.status !== 'same';
}

/** The same anchor in the older version of a diff; null when it did not exist there. */
function previousAnchor(diff: AnyDiff, a: Anchor): Anchor | null {
  if ('sheets' in diff) {
    const sheet = diff.sheets.find((s) => s.newName === a.sheet);
    if (!sheet?.oldName) return null;
    const r = sheet.rows.find((e) => e.new === a.r)?.old;
    const c = sheet.cols.find((e) => e.new === a.c)?.old;
    if (!r || !c) return null;
    return { ...a, sheet: sheet.oldName, r, c };
  }
  const block = diff.blocks.find((b) => b.newIndex === a.block);
  if (block?.oldIndex === null || block?.oldIndex === undefined) return null;
  return { ...a, block: block.oldIndex };
}
