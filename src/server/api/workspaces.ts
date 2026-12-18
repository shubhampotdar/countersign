/**
 * Routes for the app shell (people, workspaces, examples), comparing two
 * uploaded files without storing them, and workspaces.
 */
import * as api from '../../shared/api/workspaces';
import { APP_NAME } from '../../shared/glossary';
import { type IdentityCore, WORKSPACES_PER_PERSON } from '../auth/core';
import { HttpError } from '../errors';
import { FILE_KINDS, kindFromName } from '../file-kinds';
import type { ChangeRequestSearch } from '../db/tables/change-requests';
import type { Workflow } from '../workflow';
import { BUILT_IN_RUNNER } from '../workflow/checks';
import { accessTo, instance, inWorkspace, SIGNED_IN, workspaceAt } from './access';
import { RawJson, type Route, route } from './route';
import { crSummary, eventView, withUsers, withUsersAcross, versionView } from './views';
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

export function workspaceRoutes(wf: Workflow, identity: IdentityCore): Route[] {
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

  /** A page of the change requests `search` wants, newest first. */
  const requestsOf = (search: ChangeRequestSearch, query: api.ChangeRequestFilter) =>
    pageOf(
      db.changeRequests.search(
        { ...search, ...filterOf(query) },
        keyFrom(query.cursor, FIRST_DESCENDING),
        query.limit + 1,
      ),
      query.limit,
      (c) => c.id,
    );

  return [
    route(api.getBootstrap, SIGNED_IN, async (ctx) => {
      const workspaces = await workspacesOf(ctx.actor(), FIRST_ASCENDING, EMBEDDED_PAGE_SIZE);
      return {
        app: APP_NAME,
        // you, and in the demo the people you may become; others come with the pages that name them
        users: db.instance.isDemo()
          ? db.users.samples()
          : [db.users.get(ctx.actor())].filter((u) => u !== undefined),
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

    route(api.listWorkspaceFiles, inWorkspace('read', workspaceAt()), async ({ params, query }) =>
      withUsers(
        wf,
        params.id,
        await filesOf(params.id, keyFrom(query.cursor, FIRST_ASCENDING), query.limit),
      ),
    ),

    route(
      api.listWorkspaceChangeRequests,
      inWorkspace('read', workspaceAt()),
      async ({ params, query }) =>
        withUsers(
          wf,
          params.id,
          await mapPage(requestsOf({ workspaceId: params.id }, query), (cr) => crSummary(wf, cr)),
        ),
    ),

    // only workspaces the person is a member of, so a workspace they left is never searched
    route(api.searchChangeRequests, SIGNED_IN, async ({ query, actor }) =>
      withUsersAcross(
        wf,
        await mapPage(
          requestsOf({ memberId: actor(), workspaceId: query.workspace }, query),
          async (cr) => ({
            ...(await crSummary(wf, cr)),
            workspace: { id: cr.workspaceId, name: wf.workspace(cr.workspaceId).name },
          }),
        ),
      ),
    ),

    // stores nothing: two uploads compared, then let go
    route(
      api.compareFiles,
      SIGNED_IN,
      async ({ files: { a, b } }) => {
        const kind = kindFromName(a.name);
        const kindB = kindFromName(b.name);
        if (!kind || !kindB)
          throw new HttpError(
            'invalid_request',
            `Only a ${FILE_KINDS.xlsx.noun} or a ${FILE_KINDS.docx.noun} can be compared.`,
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
      },
      { writes: 'nothing' },
    ),

    route(api.getWorkspace, inWorkspace('read', workspaceAt()), async ({ params, who, found }) => {
      const workspace = wf.workspace(params.id);
      const files = await filesOf(workspace.id, FIRST_ASCENDING, EMBEDDED_PAGE_SIZE);
      const requests = await mapPage(
        requestsOf({ workspaceId: workspace.id }, { limit: EMBEDDED_PAGE_SIZE }),
        (cr) => crSummary(wf, cr),
      );
      const activity = db.events.latestInWorkspace(workspace.id, ACTIVITY_LIMIT).map(eventView);
      return withUsers(wf, workspace.id, {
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
      });
    }),

    route(api.createWorkspace, instance('create-workspace'), (ctx) => {
      // a member creates so many in all: each takes a share of the engine (auth/responsible.ts)
      const most = identity.settings.workspacesPerPerson ?? WORKSPACES_PER_PERSON;
      const creator = ctx.actor();
      if (
        identity.db.users.maker(creator)?.role !== 'admin' &&
        identity.db.workspaces.countCreatedBy(creator) >= most
      )
        throw new HttpError(
          'forbidden',
          `You have created ${most.toLocaleString('en-US')} workspaces, as many as a member may. Ask an administrator to create more, or to raise COUNTERSIGN_WORKSPACES_PER_PERSON.`,
        );
      const created = wf.createWorkspace(ctx.body.name, ctx.body.description, {
        owner: creator,
        createdBy: creator,
      });
      ctx.audit({
        action: 'workspace-created',
        target: { type: 'workspace', id: created.id, label: created.name },
        workspaceId: created.id,
      });
      return created;
    }),

    route(api.updateWorkspaceSettings, inWorkspace('administer', workspaceAt()), (ctx) => {
      const { settingsRevision, ...changes } = ctx.body;
      const updated = wf.updateWorkspaceSettings(ctx.params.id, changes, settingsRevision);
      ctx.audit({
        action: 'workspace-settings-changed',
        target: { type: 'workspace', id: updated.id, label: updated.name },
        workspaceId: updated.id,
        detail: auditedSettings(changes),
      });
      return updated;
    }),

    route(
      api.addFile,
      inWorkspace('contribute', workspaceAt()),
      async ({ params, body, files: { file }, actor, onCommit, committed }) => {
        onCommit((added) => added);
        await wf.addFile(params.id, file.name, file, actor(), body.message || 'First version');
        return committed();
      },
    ),
  ];
}

/** Settings as the audit log records them: a list of checks, or who reports each, as one line. */
function auditedSettings(
  body: api.WorkspaceSettingsBody,
): Record<string, string | number | boolean | null> {
  const detail: Record<string, string | number | boolean | null> = {};
  for (const [key, value] of Object.entries(body))
    if (value === undefined) continue;
    else if (Array.isArray(value)) detail[key] = value.join(', ');
    else if (value !== null && typeof value === 'object')
      detail[key] = Object.entries(value)
        .map(([name, by]) => `${name}: ${by}`)
        .join(', ');
    else detail[key] = value;
  return detail;
}

/** The filter of a change request list, as the database searches it. */
function filterOf(query: api.ChangeRequestFilter): ChangeRequestSearch {
  return {
    status: query.status,
    words: query.q?.split(/\s+/).filter(Boolean).slice(0, MAX_SEARCH_WORDS),
    authorId: query.author,
    reviewerId: query.reviewer,
    fileId: query.file,
  };
}

/** Words of a title search past this many are not used. */
const MAX_SEARCH_WORDS = 10;
