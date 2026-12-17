/**
 * Routes for a file: its page (Main's history, drafts, activity, key
 * outputs), blame, key outputs, returned copies, and starting a draft.
 */
import type { Anchor } from '../../engine';
import * as api from '../../shared/api/files';
import { HttpError } from '../errors';
import type { Workflow } from '../workflow';
import { OK, type Route, route } from './route';
import { eventView, withUsers, versionView } from './views';
import { EMBEDDED_PAGE_SIZE, FIRST_DESCENDING, keyFrom, mapPage, pageOf } from './pages';
import { accessTo, fileAt, inWorkspace, keyOutputAt } from './access';
import type { VersionRow } from '../db/tables/versions';
import type { DraftRow } from '../db/tables/drafts';
import { attempt, type Attempted, OUTPUTS_NOT_CHECKED } from '../workflow/read-refusals';
import type { KeyOutputRow } from '../db/tables/key-outputs';

/** Events shown in a file's activity feed. */
const ACTIVITY_LIMIT = 40;

export function fileRoutes(wf: Workflow): Route[] {
  const { db } = wf;

  /** A page of Main's versions, newest first, each with what it changed. */
  const versionsOf = async (fileId: number, below: number, limit: number) => {
    // one more than the page: it says there is a next page, and is the last version's previous
    const rows = db.versions.mainPage(fileId, below, limit + 1);
    return mapPage(
      pageOf(rows, limit, (v) => v.number),
      async (v, i) => {
        const previous = rows[i + 1];
        const cr = v.changeRequestId ? wf.cr(v.changeRequestId) : null;
        return {
          ...versionView(v),
          cr: cr && { id: cr.id, number: cr.number, title: cr.title, authorId: cr.authorId },
          // what this version changed compared with the one before it; a list never waits for it
          changes: previous ? await wf.diffSummary(previous.id, v.id, { wait: false }) : null,
        };
      },
    );
  };

  /** A page of the file's drafts, newest first. */
  const draftsOf = (fileId: number, before: number, limit: number) =>
    mapPage(
      pageOf(db.drafts.pageOfFile(fileId, before, limit + 1), limit, (d) => d.id),
      (d) => {
        const cr = db.changeRequests.latestOfDraft(d.id);
        return {
          ...d,
          head: versionView(wf.version(d.headVersionId)),
          base: versionView(wf.version(d.baseVersionId)),
          versions: db.versions.countInDraft(d.id),
          cr: cr && { id: cr.id, number: cr.number, title: cr.title, status: cr.status },
        };
      },
    );

  return [
    route(api.listFileVersions, inWorkspace('read', fileAt()), async ({ params, query, found }) =>
      withUsers(
        wf,
        found[0].workspace.id,
        await versionsOf(params.id, keyFrom(query.cursor, FIRST_DESCENDING), query.limit),
      ),
    ),

    route(api.listFileDrafts, inWorkspace('read', fileAt()), async ({ params, query, found }) =>
      withUsers(
        wf,
        found[0].workspace.id,
        await draftsOf(params.id, keyFrom(query.cursor, FIRST_DESCENDING), query.limit),
      ),
    ),

    route(api.getFile, inWorkspace('read', fileAt()), async ({ params, who, found }) => {
      const file = wf.file(params.id);
      const versions = await versionsOf(file.id, FIRST_DESCENDING, EMBEDDED_PAGE_SIZE);
      const drafts = await draftsOf(file.id, FIRST_DESCENDING, EMBEDDED_PAGE_SIZE);
      // what the engine cannot read is said, never failing the page (read-refusals.ts)
      const values: Attempted<Awaited<ReturnType<typeof wf.outputValues>>> =
        file.kind === 'xlsx'
          ? await attempt(wf.log, 'Reading the key outputs', OUTPUTS_NOT_CHECKED, () =>
              wf.outputValues(file.id, file.mainVersionId),
            )
          : { ok: true, value: [] };
      return withUsers(wf, file.workspaceId, {
        access: accessTo(who(), found[0]),
        file,
        workspace: wf.workspace(file.workspaceId),
        main: versionView(wf.version(file.mainVersionId)),
        versions: versions.items,
        versionsNextCursor: versions.nextCursor,
        drafts: drafts.items,
        draftsNextCursor: drafts.nextCursor,
        activity: db.events.latestForFile(file.id, ACTIVITY_LIMIT).map(eventView),
        keyOutputs: values.ok ? values.value : [],
        keyOutputsRefusal: values.ok ? null : values.refusal,
        defaultReviewers: db.defaultReviewers.of(file.id),
        totals: {
          versions: db.versions.countOnMain(file.id),
          drafts: db.drafts.countOfFile(file.id),
          activeDrafts: db.drafts.countActive(file.id),
        },
      });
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

    route(
      api.addKeyOutput,
      inWorkspace('manage', fileAt()),
      async ({ params, body, actor, onCommit, committed }) => {
        onCommit((added: KeyOutputRow) => added);
        await wf.addKeyOutput(params.id, body, actor());
        return committed();
      },
      { writes: 'settles' },
    ),

    route(api.removeKeyOutput, inWorkspace('manage', keyOutputAt()), ({ params, actor }) => {
      wf.removeKeyOutput(params.id, actor());
      return OK;
    }),

    route(
      api.placeCopy,
      inWorkspace('contribute', fileAt()),
      async ({ params, files: { file }, actor, onCommit, committed }) => {
        onCommit((placed: unknown) => placed);
        await wf.placeCopy(params.id, file, file.name, actor());
        return committed();
      },
      { writes: 'settles' },
    ),

    route(
      api.draftFromCopy,
      inWorkspace('contribute', fileAt()),
      async ({ params, body, actor, onCommit, committed }) => {
        onCommit((out: { draft: DraftRow; version: VersionRow }) => ({
          draft: out.draft,
          version: versionView(out.version),
        }));
        await wf.draftFromCopy(
          params.id,
          body.token,
          body.versionId,
          body.name,
          body.message,
          body.originalName,
          actor(),
        );
        return committed();
      },
    ),

    route(api.startDraft, inWorkspace('contribute', fileAt()), ({ params, body, actor }) =>
      wf.startDraft(params.id, body.name, actor()),
    ),

    route(api.getRowKeys, inWorkspace('read', fileAt()), ({ params }) => ({
      rowKeys: db.rowKeys.of(params.id),
    })),

    // "Match rows by…" (R3): changes what every reviewer's comparison matches, so it is audited
    route(api.setRowKey, inWorkspace('contribute', fileAt()), (ctx) => {
      const { sheet, column } = ctx.body;
      const rowKeys = wf.setRowKey(ctx.params.id, sheet, column, ctx.actor());
      const file = wf.file(ctx.params.id);
      ctx.audit({
        action: 'workspace-settings-changed',
        target: {
          type: 'workspace',
          id: file.workspaceId,
          label: wf.workspace(file.workspaceId).name,
        },
        workspaceId: file.workspaceId,
        detail: { file: file.name, sheet, rowKeyColumn: column },
      });
      return { rowKeys };
    }),

    // a review rule (D21): owners set it, and it is audited
    route(api.setDefaultReviewers, inWorkspace('manage', fileAt()), (ctx) => {
      const reviewers = wf.setDefaultReviewers(
        ctx.params.id,
        ctx.body.reviewers,
        ctx.actor(),
        ctx.body.shownReviewers,
      );
      const file = wf.file(ctx.params.id);
      ctx.audit({
        action: 'workspace-settings-changed',
        target: {
          type: 'workspace',
          id: file.workspaceId,
          label: wf.workspace(file.workspaceId).name,
        },
        workspaceId: file.workspaceId,
        detail: { file: file.name, defaultReviewers: reviewers.join(', ') },
      });
      return { reviewers };
    }),
  ];
}
