/**
 * Workspaces (like repositories: a set of files and the rules for merging
 * into them) and files (each with a line of Main versions), and the checks
 * every uploaded file goes through before it is stored.
 */
import { lineage, marksFor } from './lineage';
import { recalcOnOpenNotices } from './recalc-on-open';
import { settle, stillAllowed } from '../work/request-context';
import { Readable } from 'node:stream';
import type { FileKind } from '../../engine';
import type { WorkspaceRole } from '../../shared/api/members';
import type { WorkspaceSettingsBody } from '../../shared/api/workspaces';
import { WORKSPACE_ACTIONS } from '../auth/policy';
import type { StagedFile } from '../blobs/blob-store';
import { HttpError } from '../errors';
import {
  extensionFor,
  extensionOfType,
  FILE_KINDS,
  kindFromName,
  MAIN_PART_TYPES,
} from '../file-kinds';
import type { FileRow } from '../db/tables/files';
import type { WorkspaceRow } from '../db/tables/workspaces';
import type { WorkflowCore } from './core';

export const UNSUPPORTED_TYPE = `Only a ${FILE_KINDS.xlsx.noun} or a ${FILE_KINDS.docx.noun} is supported.`;

/** New file content: bytes (scripts, tests), or an upload the route has staged already (D3). */
export type Content = Buffer | StagedFile;

/** Content stored and known to be readable. */
export interface StoredContent {
  blob: string;
  size: number;
}

/** Refuse a file whose name says it is not of `kind`. */
export function checkName(kind: FileKind, name: string): void {
  const uploaded = kindFromName(name);
  if (!uploaded) throw new HttpError('invalid_request', UNSUPPORTED_TYPE);
  if (uploaded !== kind) {
    const expected = FILE_KINDS[kind].noun;
    throw new HttpError(
      'invalid_request',
      `This file is a ${expected}; you uploaded a .${name.split('.').pop()} file.`,
    );
  }
}

/** Content in the staging folder, written there first when it arrived as bytes. */
export function stage(core: WorkflowCore, content: Content): Promise<StagedFile> {
  return Buffer.isBuffer(content)
    ? core.blobs.stage(Readable.from([content]))
    : Promise.resolve(content);
}

/** The file name an upload's content must keep to: the file's own, or a new file's. */
export interface Keeps {
  name: string;
  /** the upload is a new file, named `name` by the person adding it */
  isNew: boolean;
}

/** Said of a main part whose type is in no row of MAIN_PART_TYPES. */
const OTHER = 'other';

const called = (extension: string): string =>
  MAIN_PART_TYPES[extension]?.called ?? 'an Office file of another kind';

/**
 * Refuse a staged upload whose main part has another content type than the
 * one `keeps.name`'s extension takes (MAIN_PART_TYPES): a macro workbook as
 * .xlsx, a plain one as .xlsm, a template, an add-in or a macro document
 * under a kept extension. Excel and Word open none of them under another
 * kind's extension. Judged by the package, never by the upload's own name.
 * Asked after the engine has read the file (`validate`), which holds it to
 * the limits.
 */
export async function checkFileKind(
  core: WorkflowCore,
  kind: FileKind,
  staged: StagedFile,
  keeps: Keeps,
): Promise<void> {
  const file = extensionFor(keeps.name, kind);
  const type = await core.engine.run('mainPartType', {
    file: { path: staged.path, sha256: staged.sha256 },
  });
  if (type === MAIN_PART_TYPES[file].type) return;
  const upload = extensionOfType(type) ?? OTHER;
  const app = kind === 'docx' ? 'Word' : 'Excel';
  const message = keeps.isNew
    ? `This file is ${called(upload)}, but its name ends in .${file}, and ${app} would not open it under that name. Nothing was added: ${upload === OTHER ? `add ${called(file)}` : `rename it to end in .${upload}`} instead.`
    : `“${keeps.name}” is ${called(file)}, and this file is ${called(upload)}. ${app} would not open the result, so nothing was saved. Upload ${called(file)} saved from this file, or add this one as a file of its own.`;
  throw new HttpError('file_kind_mismatch', message, { extensions: { file, upload } });
}

/**
 * Refuse anything that is not a readable file of `kind`: a different type
 * (judged by the name when there is one), an old binary Office file, a
 * password-protected file, one the engine cannot parse, or a workbook of the
 * other kind than the name `keeps` gives. A readable file is stored; a
 * refused one never reaches the store.
 */
export async function storeContent(
  core: WorkflowCore,
  kind: FileKind,
  content: Content,
  name?: string,
  keeps?: Keeps,
): Promise<StoredContent> {
  if (name) checkName(kind, name);
  const staged = await stage(core, content);
  try {
    await core.engine.run('validate', { kind, file: { path: staged.path, sha256: staged.sha256 } });
    if (keeps) await checkFileKind(core, kind, staged, keeps);
  } catch (e) {
    await core.blobs.deleteStaged(staged.path);
    throw e;
  }
  return { blob: await core.blobs.adopt(staged), size: staged.size };
}

export function createWorkspace(
  core: WorkflowCore,
  name: string,
  description: string,
  opts: {
    requiredApprovals?: number;
    requireChecks?: boolean;
    owner?: string;
    /** the account creating it, for its share of the engine (auth/responsible.ts) */
    createdBy?: string;
    /** more members and their roles (the seed's sample people) */
    members?: Readonly<Record<string, WorkspaceRole>>;
  } = {},
): WorkspaceRow {
  const { db, records } = core;
  const id = db.tx(() => {
    if (opts.owner) records.user(opts.owner);
    for (const userId of Object.keys(opts.members ?? {})) records.user(userId);
    const created = db.workspaces.insert({
      name,
      description,
      requiredApprovals: opts.requiredApprovals ?? 1,
      requireChecks: opts.requireChecks !== false,
      createdBy: opts.createdBy ?? null,
    });
    // the person who creates a workspace owns it (D8)
    if (opts.owner) db.members.put(created, opts.owner, 'owner');
    for (const [userId, role] of Object.entries(opts.members ?? {}))
      db.members.put(created, userId, role);
    return created;
  });
  return records.workspace(id);
}

/**
 * Refuse a person who cannot review in this workspace (D8) as a reviewer or
 * the impact approver: a member whose role allows reviewing.
 */
export function mustReview(
  core: WorkflowCore,
  workspaceId: number,
  userId: string,
  field: string,
): void {
  const role = core.db.members.roleOf(workspaceId, userId);
  // anyone outside the workspace gets one answer, whether or not the account exists, so it
  // cannot be used to learn which ids the instance has
  if (!role)
    throw new HttpError(
      'invalid_request',
      'That person is not a member of this workspace. Invite them first, as an owner, editor or reviewer.',
      { fields: [{ path: field, message: 'is not a member of this workspace' }] },
    );
  if (!WORKSPACE_ACTIONS.review.includes(role))
    throw new HttpError(
      'invalid_request',
      `${core.records.user(userId).name} cannot review in this workspace: only its owners, editors and reviewers can.`,
      { fields: [{ path: field, message: 'cannot review in this workspace' }] },
    );
}

/**
 * Who reports each required check, as the settings now say: the map given,
 * each for a required check and naming a member who may contribute, or the
 * one kept, less the checks no longer required.
 */
function checkReporters(
  core: WorkflowCore,
  workspaceId: number,
  requiredChecks: readonly string[],
  settings: WorkspaceSettingsBody,
  current: WorkspaceRow,
): Record<string, string> {
  const given = settings.requiredCheckReporters;
  if (!given)
    return Object.fromEntries(
      Object.entries(current.requiredCheckReporters).filter(([name]) =>
        requiredChecks.includes(name),
      ),
    );
  const reporters: Record<string, string> = {};
  for (const [name, userId] of Object.entries(given)) {
    if (userId === undefined) continue;
    const path = `requiredCheckReporters.${name}`;
    if (!requiredChecks.includes(name))
      throw new HttpError('invalid_request', `“${name}” is not a required check here.`, {
        fields: [{ path, message: 'is not a required check' }],
      });
    const role = core.db.members.roleOf(workspaceId, userId);
    if (!role || !WORKSPACE_ACTIONS.contribute.includes(role))
      throw new HttpError(
        'invalid_request',
        'That account cannot report checks in this workspace: only its owners and editors can.',
        { fields: [{ path, message: 'cannot report checks in this workspace' }] },
      );
    reporters[name] = userId;
  }
  return reporters;
}

/**
 * Change the merge rules of a workspace. Fields left undefined keep their
 * value; the contract has already checked the ranges.
 */
export function updateWorkspaceSettings(
  core: WorkflowCore,
  id: number,
  settings: WorkspaceSettingsBody,
  /** the revision the change was made on: refused if the settings changed since */
  revision?: number,
): WorkspaceRow {
  const { db, records } = core;
  const current = records.workspace(id);
  if (settings.impactApprover) mustReview(core, id, settings.impactApprover, 'impactApprover');
  const requiredChecks = settings.requiredChecks
    ? [...new Set(settings.requiredChecks)]
    : current.requiredChecks;
  const reporters = checkReporters(core, id, requiredChecks, settings, current);
  const set = db.workspaces.setRules(
    id,
    {
      requiredApprovals: settings.requiredApprovals ?? current.requiredApprovals,
      requireChecks: settings.requireChecks ?? current.requireChecks,
      dismissStaleApprovals: settings.dismissStaleApprovals ?? current.dismissStaleApprovals,
      // 0 and null both turn the rule off
      impactBps: settings.impactBps === undefined ? current.impactBps : settings.impactBps || null,
      impactApprover:
        settings.impactApprover === undefined
          ? current.impactApprover
          : settings.impactApprover || null,
      onlyOwnersMerge: settings.onlyOwnersMerge ?? current.onlyOwnersMerge,
      combineWords: settings.combineWords ?? current.combineWords,
      requiredChecks,
      requiredCheckReporters: reporters,
    },
    revision,
  );
  if (!set) changedSinceShown('The workspace’s settings');
  return records.workspace(id);
}

/** Refuse a change based on something that changed since it was shown. */
export function changedSinceShown(what: string): never {
  throw new HttpError(
    'conflict',
    `${what} changed since you opened them, so nothing was changed. Look at them again and make your change there.`,
    { reason: 'changed_since_shown' },
  );
}

/** Add a file to a workspace; its bytes become Main version 1. */
export async function addFile(
  core: WorkflowCore,
  workspaceId: number,
  name: string,
  content: Content,
  actor: string,
  message = 'First version',
): Promise<FileRow & { notices: string[] }> {
  const { db, records } = core;
  records.workspace(workspaceId);
  const kind = kindFromName(name);
  if (!kind) throw new HttpError('invalid_request', UNSUPPORTED_TYPE);
  if (db.files.nameTaken(workspaceId, name))
    throw new HttpError('conflict', 'A file with this name already exists in the workspace.', {
      reason: 'already_exists',
    });
  const { blob, size } = await storeContent(core, kind, content, undefined, { name, isNew: true });
  // a new file has no parent but the version its stamp names, if any
  const parents = await lineage(core, kind, blob, null);
  const notices = [
    ...(await core.results.of('notices', { kind, blob })),
    ...(await recalcOnOpenNotices(core, kind, blob, parents, false)),
  ];
  const notRecalculated = await marksFor(core, kind, blob, parents);
  const file = db.tx(() => {
    stillAllowed();
    // another upload of the same name may have finished while this one was read
    if (db.files.nameTaken(workspaceId, name))
      throw new HttpError('conflict', 'A file with this name already exists in the workspace.', {
        reason: 'already_exists',
      });
    const fileId = db.files.insert({ workspaceId, name, kind, createdBy: actor });
    const versionId = db.versions.insert({
      fileId,
      draftId: null,
      number: 1,
      blob,
      size,
      message,
      authorId: actor,
      source: 'initial',
      originalName: name,
      notices: JSON.stringify(notices),
      notRecalculated: JSON.stringify(notRecalculated),
    });
    db.files.setMainVersion(fileId, versionId);
    records.event(
      'file.added',
      actor,
      { workspace: workspaceId, file: fileId },
      { name, versionId },
    );
    const added = { ...records.file(fileId), notices };
    settle(added);
    return added;
  });
  return file;
}
