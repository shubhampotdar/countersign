/**
 * Routes for drafts: the draft page, adding versions (upload or in-browser
 * edits), closing, and opening a change request.
 */
import * as api from '../../shared/api/drafts';
import { modelRef } from '../work/model-ref';
import type { Impact } from '../../shared/api/records';
import type { Workflow } from '../workflow';
import { OK, type Route, route } from './route';
import { EMBEDDED_PAGE_SIZE, FIRST_DESCENDING, keyFrom } from './pages';
import { draftVersionsOf, withUsers, versionView } from './views';
import { attempt, CHANGES_NOT_CHECKED } from '../workflow/read-refusals';
import { accessTo, draftAt, inWorkspace } from './access';

export function draftRoutes(wf: Workflow): Route[] {
  const { db } = wf;
  return [
    route(api.listDraftVersions, inWorkspace('read', draftAt()), async ({ params, query, found }) =>
      withUsers(
        wf,
        found[0].workspace.id,
        await draftVersionsOf(wf, params.id, keyFrom(query.cursor, FIRST_DESCENDING), query.limit),
      ),
    ),

    route(api.getDraft, inWorkspace('read', draftAt()), async ({ params, who, found }) => {
      const draft = wf.draft(params.id);
      const file = wf.file(draft.fileId);
      // what the engine cannot do is said, never failing the read (read-refusals.ts)
      const { summary, counts, refusal } = await wf.diffSummary(
        draft.baseVersionId,
        draft.headVersionId,
      );
      const base = wf.version(draft.baseVersionId);
      const head = wf.version(draft.headVersionId);
      const main = wf.version(file.mainVersionId);
      let impact: Impact | null = null;
      if (file.kind === 'xlsx' && head.id !== base.id && wf.keyOutputs(file.id).length) {
        const rows = await attempt(wf.log, 'Working out the impact', CHANGES_NOT_CHECKED, () =>
          wf.outputImpact(file.id, { blob: modelRef(base) }, { blob: modelRef(head) }),
        );
        impact = rows.ok
          ? {
              mode: 'draft',
              from: `Starting point (Main v${base.number})`,
              to: 'this draft',
              rows: rows.value,
              note: null,
            }
          : null;
      }
      return withUsers(wf, file.workspaceId, {
        access: accessTo(who(), found[0]),
        impact,
        draft,
        file,
        workspace: wf.workspace(file.workspaceId),
        ...(({ items, nextCursor }) => ({ versions: items, versionsNextCursor: nextCursor }))(
          draftVersionsOf(wf, draft.id, FIRST_DESCENDING, EMBEDDED_PAGE_SIZE),
        ),
        base: versionView(base),
        head: versionView(head),
        cr: db.changeRequests.latestOfDraft(draft.id) ?? null,
        summary,
        counts,
        changesRefusal: refusal,
        mainMoved: main.id !== draft.baseVersionId,
        mainVersion: versionView(main),
      });
    }),

    route(
      api.uploadDraftVersion,
      inWorkspace('contribute', draftAt()),
      async ({ params, body, files: { file }, actor, onCommit, committed }) => {
        onCommit(versionView);
        await wf.addDraftVersion(
          params.id,
          file,
          body.message,
          actor(),
          'upload',
          file.name,
          body.headVersionId,
        );
        return committed();
      },
    ),

    route(
      api.editWorkbookDraft,
      inWorkspace('contribute', draftAt()),
      async ({ params, body, actor, onCommit, committed }) => {
        onCommit(versionView);
        await wf.editDraft(params.id, body.edits, body.message, actor(), body.headVersionId);
        return committed();
      },
    ),

    route(
      api.editDocumentDraft,
      inWorkspace('contribute', draftAt()),
      async ({ params, body, actor, onCommit, committed }) => {
        onCommit(versionView);
        await wf.editDocDraft(params.id, body.blocks, body.message, actor(), body.headVersionId);
        return committed();
      },
    ),

    // edits made on one version, put on the newest: a three-way merge, saved only by the next route
    route(
      api.previewRebase,
      inWorkspace('contribute', draftAt()),
      async ({ params, body }) => {
        const { conflictsFrom, ...rebase } = body;
        return wf.previewRebase(params.id, rebase, conflictsFrom);
      },
      { writes: 'nothing' },
    ),

    route(
      api.rebaseDraft,
      inWorkspace('contribute', draftAt()),
      async ({ params, body, actor, onCommit, committed }) => {
        onCommit(versionView);
        const { message, ...rebase } = body;
        await wf.rebaseDraft(params.id, rebase, message, actor());
        return committed();
      },
    ),

    // one conflict of a rebase whole, where the preview clips it
    route(
      api.getRebaseConflict,
      inWorkspace('contribute', draftAt()),
      async ({ params, body }) => {
        const { conflictId, ...rebase } = body;
        return wf.rebaseConflict(params.id, rebase, conflictId);
      },
      { writes: 'nothing' },
    ),

    route(api.closeDraft, inWorkspace('contribute', draftAt()), ({ params, actor }) => {
      wf.closeDraft(params.id, actor());
      return OK;
    }),

    route(
      api.openChangeRequest,
      inWorkspace('contribute', draftAt()),
      async ({ params, body, actor, onCommit, committed }) => {
        // answered from the write that opens it; its checks run after (checks.ts)
        onCommit((cr: unknown) => cr);
        await wf.openChangeRequest(
          params.id,
          body.title,
          body.description,
          body.reviewers,
          actor(),
        );
        return committed();
      },
      { writes: 'settles' },
    ),
  ];
}
