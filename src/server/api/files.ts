/**
 * Routes for a file: its page (Main's history, drafts, activity, key
 * outputs), blame, key outputs, returned copies, and starting a draft.
 */
import type { Anchor } from '../../engine';
import * as api from '../../shared/api/files';
import { HttpError } from '../errors';
import type { Workflow } from '../workflow';
import { OK, type Route, route } from './route';
import { eventView, usersById, versionView } from './views';
import { accessTo, fileAt, inWorkspace, keyOutputAt } from './access';

/** Events shown in a file's activity feed. */
const ACTIVITY_LIMIT = 40;

export function fileRoutes(wf: Workflow): Route[] {
  const { db } = wf;
  return [
    route(api.getFile, inWorkspace('read', fileAt()), async ({ params, who, found }) => {
      const file = wf.file(params.id);
      const mainVersions = db.versions.mainOf(file.id);
      const versions = [];
      for (const [i, v] of mainVersions.entries()) {
        const previous = mainVersions[i + 1];
        const cr = v.changeRequestId ? wf.cr(v.changeRequestId) : null;
        versions.push({
          ...versionView(v),
          cr: cr && { id: cr.id, number: cr.number, title: cr.title, authorId: cr.authorId },
          // what this version changed compared with the one before it
          changes: previous ? await wf.diffSummary(previous.id, v.id) : null,
        });
      }
      const drafts = db.drafts.ofFile(file.id).map((d) => {
        const cr = db.changeRequests.latestOfDraft(d.id);
        return {
          ...d,
          head: versionView(wf.version(d.headVersionId)),
          base: versionView(wf.version(d.baseVersionId)),
          versions: db.versions.countInDraft(d.id),
          cr: cr && { id: cr.id, number: cr.number, title: cr.title, status: cr.status },
        };
      });
      return {
        access: accessTo(who(), found[0]),
        file,
        workspace: wf.workspace(file.workspaceId),
        main: versionView(wf.version(file.mainVersionId)),
        versions,
        drafts,
        activity: db.events.latestForFile(file.id, ACTIVITY_LIMIT).map(eventView),
        keyOutputs: file.kind === 'xlsx' ? await wf.outputValues(file.id, file.mainVersionId) : [],
        users: usersById(wf),
      };
    }),

    route(api.blame, inWorkspace('read', fileAt()), ({ params, query }) => {
      const file = wf.file(params.id);
      let anchor: Anchor;
      if (file.kind === 'xlsx') {
        if (query.sheet === undefined || query.r === undefined || query.c === undefined)
          throw new HttpError('invalid_request', 'Name a cell with sheet, r and c.');
        anchor = { sheet: query.sheet, r: query.r, c: query.c };
      } else {
        if (query.block === undefined)
          throw new HttpError('invalid_request', 'Name a paragraph with block.');
        anchor = { block: query.block };
      }
      return wf.blame(file.id, anchor);
    }),

    route(api.addKeyOutput, inWorkspace('manage', fileAt()), ({ params, body, actor }) =>
      wf.addKeyOutput(params.id, body, actor()),
    ),

    route(api.removeKeyOutput, inWorkspace('manage', keyOutputAt()), ({ params, actor }) => {
      wf.removeKeyOutput(params.id, actor());
      return OK;
    }),

    route(api.placeCopy, inWorkspace('contribute', fileAt()), ({ params, files: { file } }) =>
      wf.placeCopy(params.id, file.buffer, file.name),
    ),

    route(
      api.draftFromCopy,
      inWorkspace('contribute', fileAt()),
      async ({ params, body, actor }) => {
        const out = await wf.draftFromCopy(
          params.id,
          body.token,
          body.versionId,
          body.name,
          body.message,
          body.originalName,
          actor(),
        );
        return { draft: out.draft, version: versionView(out.version) };
      },
    ),

    route(api.startDraft, inWorkspace('contribute', fileAt()), ({ params, body, actor }) =>
      wf.startDraft(params.id, body.name, actor()),
    ),
  ];
}
