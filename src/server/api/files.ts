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

/** Events shown in a file's activity feed. */
const ACTIVITY_LIMIT = 40;

export function fileRoutes(wf: Workflow): Route[] {
  const { db } = wf;
  return [
    route(api.getFile, async ({ params }) => {
      const file = wf.file(params.id);
      const mainVersions = db.versions.mainOf(file.id);
      const versions = [];
      for (const [i, v] of mainVersions.entries()) {
        const previous = mainVersions[i + 1];
        const cr = v.change_request_id ? wf.cr(v.change_request_id) : null;
        versions.push({
          ...versionView(v),
          cr: cr && { id: cr.id, number: cr.number, title: cr.title, author_id: cr.author_id },
          // what this version changed compared with the one before it
          changes: previous ? await wf.diffSummary(previous.id, v.id) : null,
        });
      }
      const drafts = db.drafts.ofFile(file.id).map((d) => {
        const cr = db.changeRequests.latestOfDraft(d.id);
        return {
          ...d,
          head: versionView(wf.version(d.head_version_id)),
          base: versionView(wf.version(d.base_version_id)),
          versions: db.versions.countInDraft(d.id),
          cr: cr && { id: cr.id, number: cr.number, title: cr.title, status: cr.status },
        };
      });
      return {
        file,
        workspace: wf.workspace(file.workspace_id),
        main: versionView(wf.version(file.main_version_id)),
        versions,
        drafts,
        activity: db.events.latestForFile(file.id, ACTIVITY_LIMIT).map(eventView),
        keyOutputs:
          file.kind === 'xlsx' ? await wf.outputValues(file.id, file.main_version_id) : [],
        users: usersById(wf),
      };
    }),

    route(api.blame, ({ params, query }) => {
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

    route(api.addKeyOutput, ({ params, body, actor }) => wf.addKeyOutput(params.id, body, actor())),

    route(api.removeKeyOutput, ({ params, actor }) => {
      wf.removeKeyOutput(params.id, actor());
      return OK;
    }),

    route(api.placeCopy, ({ params, files: { file } }) =>
      wf.placeCopy(params.id, file.buffer, file.name),
    ),

    route(api.draftFromCopy, async ({ params, body, actor }) => {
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
    }),

    route(api.startDraft, ({ params, body, actor }) =>
      wf.startDraft(params.id, body.name, actor()),
    ),
  ];
}
