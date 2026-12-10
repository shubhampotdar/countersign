/**
 * Routes for the app shell (people, workspaces, examples), comparing two
 * uploaded files without storing them, and workspaces.
 */
import * as api from '../../shared/api/workspaces';
import { APP_NAME } from '../../shared/glossary';
import { HttpError } from '../errors';
import { kindFromName } from '../file-kinds';
import type { IdentityCore } from '../auth/core';
import type { Workflow } from '../workflow';
import { BUILT_IN_RUNNER } from '../workflow/checks';
import { accessTo, instance, inWorkspace, SIGNED_IN, workspaceAt } from './access';
import { RawJson, type Route, route } from './route';
import { crSummary, eventView, usersById, versionView } from './views';
import {
  EMBEDDED_PAGE_SIZE,
  FIRST_ASCENDING,
  FIRST_DESCENDING,
  keyFrom,
  mapPage,
  pageOf,
} from './pages';

/** Events shown in a workspace's activity feed. */
const ACTIVITY_LIMIT = 40;

/** Where file contents are kept, in words, until the instance information replaces it. */
const STORAGE_DESCRIPTION = 'Local disk';

export function workspaceRoutes(wf: Workflow, limits: IdentityCore['limits']): Route[] {
  const { db } = wf;

  /** A page of someone's workspaces, oldest first. */
  const workspacesOf = (userId: string, after: number, limit: number) =>
    mapPage(
      pageOf(db.workspaces.pageOfMember(userId, after, limit + 1), limit, (w) => w.id),
      (w) => ({
        ...w,
        files: db.files.countInWorkspace(w.id),
        openRequests: db.changeRequests.countOpenInWorkspace(w.id),
      }),
    );

  /** A page of a workspace's files, oldest first. */
  const filesOf = (workspaceId: number, after: number, limit: number) =>
    mapPage(
      pageOf(db.files.pageInWorkspace(workspaceId, after, limit + 1), limit, (f) => f.id),
      (f) => ({
        ...f,
        main: versionView(wf.version(f.mainVersionId)),
        openRequests: db.changeRequests.countOpenForFile(f.id),
        activeDrafts: db.drafts.countActive(f.id),
      }),
    );

  /** A page of a workspace's change requests, newest first. */
  const requestsOf = (workspaceId: number, before: number, limit: number) =>
    mapPage(
      pageOf(db.changeRequests.pageInWorkspace(workspaceId, before, limit + 1), limit, (c) => c.id),
      (cr) => crSummary(wf, cr),
    );

  return [
    route(api.getBootstrap, SIGNED_IN, async (ctx) => {
      const workspaces = await workspacesOf(ctx.actor(), FIRST_ASCENDING, EMBEDDED_PAGE_SIZE);
      return {
        app: APP_NAME,
        // only people you share a workspace with, and you
        users: db.users.colleaguesOf(ctx.actor()),
        workspaces: workspaces.items,
        workspacesNextCursor: workspaces.nextCursor,
        storage: STORAGE_DESCRIPTION,
        runner: BUILT_IN_RUNNER,
        examples: wf.kindExamples(),
      };
    }),

    route(api.listWorkspaces, SIGNED_IN, ({ query, actor }) =>
      workspacesOf(actor(), keyFrom(query.cursor, FIRST_ASCENDING), query.limit),
    ),

    route(api.listWorkspaceFiles, inWorkspace('read', workspaceAt()), ({ params, query }) =>
      filesOf(params.id, keyFrom(query.cursor, FIRST_ASCENDING), query.limit),
    ),

    route(
      api.listWorkspaceChangeRequests,
      inWorkspace('read', workspaceAt()),
      ({ params, query }) =>
        requestsOf(params.id, keyFrom(query.cursor, FIRST_DESCENDING), query.limit),
    ),

    route(api.compareFiles, SIGNED_IN, async ({ files: { a, b } }) => {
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
        sizes: { a: a.size, b: b.size },
      };
      // nothing is stored: the two files are read where they were staged, and discarded after
      const out = await wf.engine.run('compareUploads', { kind, a, b });
      const raw = {
        diff: new RawJson(out.diff),
        before: new RawJson(out.before),
        after: new RawJson(out.after),
      };
      const ms = Date.now() - started;
      if (kind === 'xlsx') return { kind, ...raw, ...extra, ms };
      return { kind, ...raw, ...extra, ms };
    }),

    route(api.getWorkspace, inWorkspace('read', workspaceAt()), async ({ params, who, found }) => {
      const workspace = wf.workspace(params.id);
      const files = await filesOf(workspace.id, FIRST_ASCENDING, EMBEDDED_PAGE_SIZE);
      const requests = await requestsOf(workspace.id, FIRST_DESCENDING, EMBEDDED_PAGE_SIZE);
      const activity = db.events.latestInWorkspace(workspace.id, ACTIVITY_LIMIT).map(eventView);
      return {
        access: accessTo(who(), found[0]),
        workspace,
        files: files.items,
        filesNextCursor: files.nextCursor,
        requests: requests.items,
        requestsNextCursor: requests.nextCursor,
        totals: (({ open, merged, closed }) => ({
          files: db.files.countInWorkspace(workspace.id),
          openRequests: open,
          mergedRequests: merged,
          closedRequests: closed,
        }))(db.changeRequests.countByStatus(workspace.id)),
        activity,
        users: usersById(wf),
      };
    }),

    route(api.createWorkspace, instance('create-workspace'), (ctx) => {
      limits.createWorkspace.take(ctx.actor());
      const created = wf.createWorkspace(ctx.body.name, ctx.body.description, {
        owner: ctx.actor(),
      });
      ctx.audit({
        action: 'workspace-created',
        target: { type: 'workspace', id: created.id, label: created.name },
        workspaceId: created.id,
      });
      return created;
    }),

    route(api.updateWorkspaceSettings, inWorkspace('administer', workspaceAt()), (ctx) => {
      const updated = wf.updateWorkspaceSettings(ctx.params.id, ctx.body);
      ctx.audit({
        action: 'workspace-settings-changed',
        target: { type: 'workspace', id: updated.id, label: updated.name },
        workspaceId: updated.id,
        detail: auditedSettings(ctx.body),
      });
      return updated;
    }),

    route(
      api.addFile,
      inWorkspace('contribute', workspaceAt()),
      ({ params, body, files: { file }, actor }) =>
        wf.addFile(params.id, file.name, file, actor(), body.message || 'First version'),
    ),
  ];
}

/** Settings as the audit log records them: a list of checks as one line. */
function auditedSettings(
  body: api.WorkspaceSettingsBody,
): Record<string, string | number | boolean | null> {
  const detail: Record<string, string | number | boolean | null> = {};
  for (const [key, value] of Object.entries(body))
    if (value !== undefined) detail[key] = Array.isArray(value) ? value.join(', ') : value;
  return detail;
}
