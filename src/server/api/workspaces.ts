/**
 * Routes for the app shell (people, workspaces, examples), comparing two
 * uploaded files without storing them, and workspaces.
 */
import { engineFor, type FileKind, kindFromName, type ModelOf } from '../../engine';
import * as api from '../../shared/api/workspaces';
import { APP_NAME } from '../../shared/glossary';
import { HttpError, unreadableFile } from '../errors';
import type { Workflow } from '../workflow';
import { BUILT_IN_RUNNER } from '../workflow/checks';
import { UNREADABLE } from '../workflow/files';
import { type Route, route, type UploadedFile } from './route';
import { crSummary, eventView, usersById, versionView } from './views';

/** Events shown in a workspace's activity feed. */
const ACTIVITY_LIMIT = 40;
/** Parse one file of a comparison; a refusal names the file. */
async function parseNamed<K extends FileKind>(kind: K, file: UploadedFile): Promise<ModelOf<K>> {
  try {
    return await engineFor(kind).parse(file.buffer);
  } catch (e) {
    const refusal = unreadableFile(e, UNREADABLE);
    throw new HttpError(refusal.code, `“${file.name}”: ${refusal.message}`, {}, { cause: e });
  }
}

/** Where file contents are kept, in words, until the instance information replaces it. */
const STORAGE_DESCRIPTION = 'Local disk';

export function workspaceRoutes(wf: Workflow): Route[] {
  const { db } = wf;
  return [
    route(api.getBootstrap, () => ({
      app: APP_NAME,
      users: db.users.all(),
      workspaces: db.workspaces.all().map((w) => ({
        ...w,
        files: db.files.countInWorkspace(w.id),
        openRequests: db.changeRequests.countOpenInWorkspace(w.id),
      })),
      storage: STORAGE_DESCRIPTION,
      runner: BUILT_IN_RUNNER,
      examples: wf.kindExamples(),
    })),

    route(api.compareFiles, async ({ files: { a, b } }) => {
      const kind = kindFromName(a.name);
      const kindB = kindFromName(b.name);
      if (!kind || !kindB)
        throw new HttpError(
          'invalid_request',
          'Only .xlsx workbooks and .docx documents can be compared.',
        );
      if (kind !== kindB)
        throw new HttpError(
          'invalid_request',
          'Compare two workbooks or two documents, not one of each.',
        );
      const started = Date.now();
      const extra = {
        names: { a: a.name, b: b.name },
        sizes: { a: a.buffer.length, b: b.buffer.length },
      };
      if (kind === 'xlsx') {
        const before = await parseNamed('xlsx', a);
        const after = await parseNamed('xlsx', b);
        const diff = engineFor('xlsx').diff(before, after);
        return { kind, diff, before, after, ...extra, ms: Date.now() - started };
      }
      const before = await parseNamed('docx', a);
      const after = await parseNamed('docx', b);
      const diff = engineFor('docx').diff(before, after);
      return { kind, diff, before, after, ...extra, ms: Date.now() - started };
    }),

    route(api.getWorkspace, async ({ params }) => {
      const workspace = wf.workspace(params.id);
      const files = db.files.inWorkspace(workspace.id).map((f) => ({
        ...f,
        main: versionView(wf.version(f.mainVersionId)),
        openRequests: db.changeRequests.countOpenForFile(f.id),
        activeDrafts: db.drafts.countActive(f.id),
      }));
      const requests = [];
      for (const cr of db.changeRequests.inWorkspace(workspace.id))
        requests.push(await crSummary(wf, cr));
      const activity = db.events.latestInWorkspace(workspace.id, ACTIVITY_LIMIT).map(eventView);
      return { workspace, files, requests, activity, users: usersById(wf) };
    }),

    route(api.createWorkspace, ({ body, actor }) =>
      wf.createWorkspace(body.name, body.description, { owner: actor() }),
    ),

    route(api.updateWorkspaceSettings, ({ params, body }) =>
      wf.updateWorkspaceSettings(params.id, body),
    ),

    route(api.addFile, ({ params, body, files: { file }, actor }) =>
      wf.addFile(params.id, file.name, file.buffer, actor(), body.message || 'First version'),
    ),
  ];
}
