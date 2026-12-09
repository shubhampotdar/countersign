/**
 * Routes for drafts: the draft page, adding versions (upload or in-browser
 * edits), closing, and opening a change request.
 */
import * as api from '../../shared/api/drafts';
import type { Impact } from '../../shared/api/records';
import type { Workflow } from '../workflow';
import { OK, type Route, route } from './route';
import { usersById, versionView } from './views';

export function draftRoutes(wf: Workflow): Route[] {
  const { db } = wf;
  return [
    route(api.getDraft, async ({ params }) => {
      const draft = wf.draft(params.id);
      const file = wf.file(draft.file_id);
      const { summary, counts } = await wf.diffSummary(
        draft.base_version_id,
        draft.head_version_id,
      );
      const base = wf.version(draft.base_version_id);
      const head = wf.version(draft.head_version_id);
      const main = wf.version(file.main_version_id);
      let impact: Impact | null = null;
      if (file.kind === 'xlsx' && head.id !== base.id && wf.keyOutputs(file.id).length) {
        const [baseModel, headModel] = await Promise.all([
          wf.model('xlsx', base.blob),
          wf.model('xlsx', head.blob),
        ]);
        impact = {
          mode: 'draft',
          from: `Starting point (Main v${base.number})`,
          to: 'this draft',
          rows: await wf.outputImpact(file.id, baseModel, headModel),
          note: null,
        };
      }
      return {
        impact,
        draft,
        file,
        workspace: wf.workspace(file.workspace_id),
        versions: db.versions.ofDraft(draft.id, 'newest first').map(versionView),
        base: versionView(base),
        head: versionView(head),
        cr: db.changeRequests.latestOfDraft(draft.id) ?? null,
        summary,
        counts,
        mainMoved: main.id !== draft.base_version_id,
        mainVersion: versionView(main),
        users: usersById(wf),
      };
    }),

    route(api.uploadDraftVersion, async ({ params, body, files: { file }, actor }) =>
      versionView(
        await wf.addDraftVersion(
          params.id,
          file.buffer,
          body.message,
          actor(),
          'upload',
          file.name,
        ),
      ),
    ),

    route(api.editWorkbookDraft, async ({ params, body, actor }) =>
      versionView(await wf.editDraft(params.id, body.edits, body.message, actor())),
    ),

    route(api.editDocumentDraft, async ({ params, body, actor }) =>
      versionView(await wf.editDocDraft(params.id, body.blocks, body.message, actor())),
    ),

    route(api.closeDraft, ({ params, actor }) => {
      wf.closeDraft(params.id, actor());
      return OK;
    }),

    route(api.openChangeRequest, ({ params, body, actor }) =>
      wf.openChangeRequest(params.id, body.title, body.description, body.reviewers, actor()),
    ),
  ];
}
