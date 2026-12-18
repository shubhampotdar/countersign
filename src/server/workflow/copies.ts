/**
 * Copies that leave and come back. Every download is stamped with the
 * version it came from (a custom document property, see engine/stamp.ts).
 * When a copy comes back by email or from a shared drive, the stamp says
 * exactly which version it started from; without one, the closest version by
 * content is offered as a stated guess.
 */
import { stillAllowed, settle } from '../work/request-context';
import { modelRef } from '../work/model-ref';
import type { Stamp } from '../../engine';
import { HttpError } from '../errors';
import type { PlacedCopy } from '../../shared/api/files';
import { COPY_TOKEN_MINUTES } from '../../shared/api/files';
import { keysFor } from './comparisons';
import { newSecret } from '../auth/secrets';
import { hashToken } from '../db/tables/placed-copies';
import type { DraftRow } from '../db/tables/drafts';
import type { VersionRow } from '../db/tables/versions';
import type { WorkflowCore } from './core';
import { addStoredVersion, type NewDraft } from './drafts';
import { checkName, checkFileKind, type Content, stage } from './files';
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
  const { db, records } = core;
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
  const bytes = await core.engine.run('stamp', {
    blob: v.blob,
    stamp,
    secret: db.instanceKeys.get('stamp-hmac'),
  });
  return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
}

/**
 * Work out which version a returned copy was based on: exactly, from its
 * stamp, or as a stated guess from content. The upload is stored, and a
 * token for it handed out, so this person can open it as a draft next.
 */
export async function placeCopy(
  core: WorkflowCore,
  fileId: number,
  content: Content,
  originalName: string,
  actor: string,
): Promise<PlacedCopy> {
  const { db, records } = core;
  const file = records.file(fileId);
  checkName(file.kind, originalName);
  const staged = await stage(core, content);
  // the copy is checked as it is read; one that cannot be read never reaches the store
  const reading = await core.engine.run('readCopy', {
    kind: file.kind,
    file: { path: staged.path, sha256: staged.sha256 },
    secret: db.instanceKeys.get('stamp-hmac'),
  });
  try {
    // a copy keeps to the file's kind of workbook, as a new version must
    await checkFileKind(core, file.kind, staged, { name: file.name, isNew: false });
  } catch (e) {
    await core.blobs.deleteStaged(staged.path);
    throw e;
  }
  const blob = await core.blobs.adopt(staged);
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
    const versions: VersionRow[] = [];
    const seen = new Set<string>();
    for (const version of db.versions.allOf(fileId)) {
      if (seen.has(version.blob)) continue;
      seen.add(version.blob);
      versions.push(version);
    }
    const closest = await core.results.of('closest', {
      kind: file.kind,
      blob,
      candidates: versions.map((version) => version.blob),
    });
    const best = closest && { version: versions[closest.index], similarity: closest.similarity };
    if (best) {
      const scale = 10 ** SIMILARITY_DECIMALS;
      const similarity = Math.round(best.similarity * scale) / scale;
      match = { how: 'guess', version: best.version, similarity };
    }
  }
  if (!match) throw new HttpError('invalid_request', 'This file has no versions to compare with.');
  const v = match.version;
  const diff = await core.results.of('diff', {
    kind: file.kind,
    a: modelRef(v),
    b: blob,
    ...keysFor(db, file.id),
  });
  const draft = v.draftId ? records.draft(v.draftId) : null;
  let suggestion: PlacedCopy['suggestion'] = 'new-draft';
  if (draft) suggestion = draft.status === 'active' ? 'add-to-draft' : 'new-draft-from-base';
  const main = records.version(file.mainVersionId);
  // not the content hash, which versions, evidence and stamps show: random, kept only hashed
  const token = newSecret();
  // one write: the candidate, and the answer that names it
  return db.immediate(() => {
    stillAllowed();
    db.placedCopies.add(
      hashToken(token),
      // what it would be added to, as it is now: opened later, it is added only if still so
      {
        userId: actor,
        fileId,
        blob,
        draftHeadId: draft?.status === 'active' ? draft.headVersionId : null,
      },
      Date.now() + COPY_TOKEN_MINUTES * 60_000,
    );
    const placed = {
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
    settle(placed);
    return placed;
  });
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
  const { db, records, blobs } = core;
  const file = records.file(fileId);
  // one answer for every token that does not work, whatever the reason
  const tokenHash = hashToken(token);
  const placed = db.placedCopies.peek(tokenHash, actor, fileId, Date.now());
  const blob = placed?.blob;
  if (!placed || !blob || !(await blobs.has(blob))) expired();
  // the token is used by the write that drafts from it, in its transaction: a request that
  // fails before it leaves the token to try again, and of two at once, one drafts
  const takeToken = (): void => {
    if (!db.placedCopies.use(tokenHash, actor, fileId, Date.now())) expired();
  };
  return draftFromPlaced(
    core,
    file.id,
    blob,
    versionId,
    name,
    message,
    originalName,
    actor,
    placed.draftHeadId,
    takeToken,
  );
}

/** One answer for every bad token: used, expired or never issued. */
function expired(): never {
  throw new HttpError('conflict', 'Upload the copy again.', { reason: 'copy_expired' });
}

async function draftFromPlaced(
  core: WorkflowCore,
  fileId: number,
  blob: string,
  versionId: number,
  name: string,
  message: string,
  originalName: string,
  actor: string,
  /** the draft's newest version when the copy was placed into it */
  shownHead: number | null,
  /** in the writing transaction */
  takeToken: () => void,
): Promise<{ draft: DraftRow; version: VersionRow }> {
  const { records, blobs } = core;
  const file = records.file(fileId);
  const v = records.versionOf(fileId, versionId);
  const stored = { blob, size: await blobs.size(blob) };
  const sourceDraft = v.draftId ? records.draft(v.draftId) : null;
  let into: number | NewDraft;
  if (sourceDraft?.status === 'active') {
    // a version added since the copy was placed: adding it on top would undo that one
    if (shownHead !== null && sourceDraft.headVersionId !== shownHead)
      throw new HttpError(
        'conflict',
        'A version was added to the draft since you placed this copy, so it was not added. Place the copy again to see what it changes now.',
        { reason: 'head_moved' },
      );
    into = sourceDraft.id;
  } else {
    // a new draft, started by the same write that adds the copy to it
    const baseVersionId = sourceDraft ? sourceDraft.baseVersionId : v.id;
    into = { fileId, name: name || `Returned copy: ${originalName}`, baseVersionId };
  }
  let made: { draft: DraftRow; version: VersionRow } | undefined;
  await addStoredVersion(
    core,
    into,
    stored,
    message || `Returned copy of ${records.versionLabel(v)}`,
    actor,
    'upload',
    typeof into === 'number' ? records.draft(into).headVersionId : into.baseVersionId,
    {
      originalName,
      // the copy was made from `v`: its marks are what it inherits
      descendsFrom: v.id,
      alsoInWrite: (version) => {
        takeToken();
        const { draftId } = version;
        if (draftId === null) throw new Error('A returned copy was added outside a draft');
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
        made = { draft: records.draft(draftId), version };
        return made;
      },
    },
  );
  if (!made) throw new Error('The copy was added without its draft');
  return made;
}
