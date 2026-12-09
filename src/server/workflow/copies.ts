/**
 * Copies that leave and come back. Every download is stamped with the
 * version it came from (a custom document property, see engine/stamp.ts).
 * When a copy comes back by email or from a shared drive, the stamp says
 * exactly which version it started from; without one, the closest version by
 * content is offered as a stated guess.
 */
import { contentSimilarity, engineFor, readStamp, type Stamp, stampPackage } from '../../engine';
import { HttpError } from '../errors';
import type { PlacedCopy } from '../../shared/api/files';
import { BLOB_HASH } from '../blobs/blob-store';
import type { DraftRow } from '../db/tables/drafts';
import type { VersionRow } from '../db/tables/versions';
import type { WorkflowCore } from './core';
import { addDraftVersion, startDraft } from './drafts';
import { validateUpload } from './files';

/** Two versions closer than this in similarity count as a tie; the first (newest Main) wins. */
const SIMILARITY_TIE = 1e-9;
/** Similarity is shown to three decimals. */
const SIMILARITY_DECIMALS = 3;

interface Match {
  how: 'stamp' | 'guess';
  version: VersionRow;
  similarity?: number;
  stamp?: Stamp;
  /** the stamp's HMAC matched this installation's key */
  verified?: boolean;
}

/** The bytes handed out for a version, stamped with where they came from. */
export async function stampedDownload(
  core: WorkflowCore,
  versionId: number,
  actor: string,
): Promise<Buffer> {
  const { db, records, blobs } = core;
  const v = records.version(versionId);
  const file = records.file(v.fileId);
  const stamp: Stamp = {
    versionId: v.id,
    fileId: file.id,
    fileName: file.name,
    label: records.versionLabel(v),
    sha256: v.blob,
    downloadedAt: db.now(),
    downloadedBy: records.user(actor).name,
  };
  return stampPackage(await blobs.get(v.blob), stamp, {
    secret: db.instanceKeys.get('stamp-hmac'),
  });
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
  const { db, records, models, blobs } = core;
  const file = records.file(fileId);
  await validateUpload(file.kind, buf, originalName);
  const token = await blobs.put(buf);
  const upload = await engineFor(file.kind).parse(buf);
  const reading = await readStamp(buf, { secret: db.instanceKeys.get('stamp-hmac') });
  const stamp = reading?.stamp;
  let match: Match | null = null;
  if (stamp) {
    const stamped = db.versions.get(stamp.versionId);
    // the stamp counts only if it names a version of this file with the same original bytes
    if (stamped && stamped.fileId === fileId && stamped.blob === stamp.sha256)
      match = { how: 'stamp', version: stamped, stamp, verified: reading.verified };
  }
  if (!match) {
    // Main versions first, newest first, so a tie goes to the most recent Main
    const versions = db.versions.allOf(fileId);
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
  if (!match) throw new HttpError('invalid_request', 'This file has no versions to compare with.');
  const v = match.version;
  const diff = engineFor(file.kind).diff(await models.get(file.kind, v.blob), upload);
  const draft = v.draftId ? records.draft(v.draftId) : null;
  let suggestion: PlacedCopy['suggestion'] = 'new-draft';
  if (draft) suggestion = draft.status === 'active' ? 'add-to-draft' : 'new-draft-from-base';
  const main = records.version(file.mainVersionId);
  return {
    token,
    how: match.how,
    similarity: match.similarity ?? null,
    stamp: match.stamp
      ? {
          downloadedAt: match.stamp.downloadedAt,
          downloadedBy: match.stamp.downloadedBy ?? null,
          verified: match.verified ?? false,
        }
      : null,
    foreignStamp: stamp && !match.stamp ? { fileName: stamp.fileName, label: stamp.label } : null,
    version: {
      id: v.id,
      number: v.number,
      draftId: v.draftId,
      tag: v.tag,
      locked: v.locked,
      createdAt: v.createdAt,
      label: records.versionLabel(v),
    },
    draft: draft
      ? {
          id: draft.id,
          name: draft.name,
          status: draft.status,
          baseVersionId: draft.baseVersionId,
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
  const { records, blobs } = core;
  const file = records.file(fileId);
  if (!BLOB_HASH.test(token) || !(await blobs.has(token)))
    throw new HttpError('invalid_request', 'Upload the copy again.');
  const v = records.version(versionId);
  if (v.fileId !== fileId)
    throw new HttpError('invalid_request', 'That version belongs to another file.');
  const buf = await blobs.get(token);
  const sourceDraft = v.draftId ? records.draft(v.draftId) : null;
  let draftId: number;
  if (sourceDraft?.status === 'active') {
    draftId = sourceDraft.id;
  } else {
    const base = sourceDraft ? sourceDraft.baseVersionId : v.id;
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
    { workspace: file.workspaceId, file: fileId },
    {
      draftId,
      name: records.draft(draftId).name,
      matchText: records.versionLabel(v),
      versionId: v.id,
    },
  );
  return { draft: records.draft(draftId), version };
}
