/**
 * Copies that leave and come back. Every download is stamped with the
 * version it came from (a custom document property, see engine/stamp.ts).
 * When a copy comes back by email or from a shared drive, the stamp says
 * exactly which version it started from; without one, the closest version by
 * content is offered as a stated guess.
 */
import { contentSimilarity, engineFor, readStamp, type Stamp, stampPackage } from '../../engine';
import { HttpError } from '../errors';
import type { DraftRow, DraftStatus, VersionRow } from '../rows';
import type { WorkflowCore } from './core';
import { addDraftVersion, startDraft } from './drafts';
import { validateUpload } from './files';

/** Two versions closer than this in similarity count as a tie; the first (newest Main) wins. */
const SIMILARITY_TIE = 1e-9;
/** Similarity is shown to three decimals. */
const SIMILARITY_DECIMALS = 3;
const BLOB_HASH = /^[a-f0-9]{64}$/;

/** What the "Where does this copy belong?" screen shows. */
export interface PlacedCopy {
  /** the upload's content hash, sent back to turn it into a draft */
  token: string;
  how: 'stamp' | 'guess';
  similarity: number | null;
  stamp: { downloadedAt: string; downloadedBy: string | null } | null;
  /** a stamp from another file: the copy was not downloaded from this one */
  foreignStamp: { fileName: string; label: string } | null;
  version: {
    id: number;
    number: number;
    draft_id: number | null;
    tag: string | null;
    locked: boolean;
    created_at: string;
    label: string;
  };
  draft: { id: number; name: string; status: DraftStatus; base_version_id: number } | null;
  isCurrentMain: boolean;
  mainNumber: number;
  summary: string;
  unchanged: boolean;
  suggestion: 'new-draft' | 'add-to-draft' | 'new-draft-from-base';
  originalName: string;
}

interface Match {
  how: 'stamp' | 'guess';
  version: VersionRow;
  similarity?: number;
  stamp?: Stamp;
}

/** The bytes handed out for a version, stamped with where they came from. */
export async function stampedDownload(
  core: WorkflowCore,
  versionId: number,
  actor: string,
): Promise<Buffer> {
  const { db, records, storage } = core;
  const v = records.version(versionId);
  const file = records.file(v.file_id);
  const stamp: Stamp = {
    versionId: v.id,
    fileId: file.id,
    fileName: file.name,
    label: records.versionLabel(v),
    sha256: v.blob,
    downloadedAt: db.now(),
    downloadedBy: records.user(actor).name,
  };
  return stampPackage(await storage.get(v.blob), stamp);
}

/**
 * Work out which version a returned copy was based on: exactly, from its
 * stamp, or as a stated guess from content. The upload is stored by content
 * hash so it can be opened as a draft next.
 */
export async function placeCopy(
  core: WorkflowCore,
  fileId: number,
  buf: Buffer,
  originalName: string,
): Promise<PlacedCopy> {
  const { db, records, models, storage } = core;
  const file = records.file(fileId);
  await validateUpload(file.kind, buf, originalName);
  const token = await storage.put(buf);
  const upload = await engineFor(file.kind).parse(buf);
  const stamp = await readStamp(buf);
  let match: Match | null = null;
  if (stamp) {
    const stamped = db.get<VersionRow>('SELECT * FROM versions WHERE id = ?', stamp.versionId);
    // the stamp counts only if it names a version of this file with the same original bytes
    if (stamped && stamped.file_id === fileId && stamped.blob === stamp.sha256)
      match = { how: 'stamp', version: stamped, stamp };
  }
  if (!match) {
    // Main versions first, newest first, so a tie goes to the most recent Main
    const versions = db.all<VersionRow>(
      'SELECT * FROM versions WHERE file_id = ? ORDER BY draft_id IS NOT NULL, number DESC',
      fileId,
    );
    let best: { version: VersionRow; similarity: number } | null = null;
    const seen = new Set<string>();
    for (const version of versions) {
      if (seen.has(version.blob)) continue;
      seen.add(version.blob);
      const similarity = contentSimilarity(await models.get(file.kind, version.blob), upload);
      if (!best || similarity > best.similarity + SIMILARITY_TIE) best = { version, similarity };
    }
    if (best) {
      const scale = 10 ** SIMILARITY_DECIMALS;
      const similarity = Math.round(best.similarity * scale) / scale;
      match = { how: 'guess', version: best.version, similarity };
    }
  }
  if (!match) throw new HttpError(400, 'This file has no versions to compare with.');
  const v = match.version;
  const diff = engineFor(file.kind).diff(await models.get(file.kind, v.blob), upload);
  const draft = v.draft_id ? records.draft(v.draft_id) : null;
  let suggestion: PlacedCopy['suggestion'] = 'new-draft';
  if (draft) suggestion = draft.status === 'active' ? 'add-to-draft' : 'new-draft-from-base';
  const main = records.version(file.main_version_id);
  return {
    token,
    how: match.how,
    similarity: match.similarity ?? null,
    stamp: match.stamp
      ? { downloadedAt: match.stamp.downloadedAt, downloadedBy: match.stamp.downloadedBy ?? null }
      : null,
    foreignStamp: stamp && !match.stamp ? { fileName: stamp.fileName, label: stamp.label } : null,
    version: {
      id: v.id,
      number: v.number,
      draft_id: v.draft_id,
      tag: v.tag,
      locked: !!v.locked,
      created_at: v.created_at,
      label: records.versionLabel(v),
    },
    draft: draft
      ? {
          id: draft.id,
          name: draft.name,
          status: draft.status,
          base_version_id: draft.base_version_id,
        }
      : null,
    isCurrentMain: v.id === main.id,
    mainNumber: main.number,
    summary: diff.summary,
    unchanged: diff.summary === 'No changes',
    suggestion,
    originalName,
  };
}

/**
 * Turn a placed copy into a draft version: added to the draft it came from
 * if that draft is still active, otherwise in a new draft starting from the
 * version it was based on (or, for a closed draft, from that draft's start).
 */
export async function draftFromCopy(
  core: WorkflowCore,
  fileId: number,
  token: string,
  versionId: number,
  name: string,
  message: string,
  originalName: string,
  actor: string,
): Promise<{ draft: DraftRow; version: VersionRow }> {
  const { records, storage } = core;
  const file = records.file(fileId);
  if (!BLOB_HASH.test(token) || !(await storage.has(token)))
    throw new HttpError(400, 'Upload the copy again.');
  const v = records.version(versionId);
  if (v.file_id !== fileId) throw new HttpError(400, 'That version belongs to another file.');
  const buf = await storage.get(token);
  const sourceDraft = v.draft_id ? records.draft(v.draft_id) : null;
  let draftId: number;
  if (sourceDraft?.status === 'active') {
    draftId = sourceDraft.id;
  } else {
    const base = sourceDraft ? sourceDraft.base_version_id : v.id;
    draftId = startDraft(core, fileId, name || `Returned copy: ${originalName}`, actor, base).id;
  }
  const version = await addDraftVersion(
    core,
    draftId,
    buf,
    message || `Returned copy of ${records.versionLabel(v)}`,
    actor,
    'upload',
    originalName,
  );
  records.event(
    'draft.from_copy',
    actor,
    { workspace: file.workspace_id, file: fileId },
    {
      draftId,
      name: records.draft(draftId).name,
      matchText: records.versionLabel(v),
      versionId: v.id,
    },
  );
  return { draft: records.draft(draftId), version };
}
