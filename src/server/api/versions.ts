/**
 * Routes for versions: viewing, downloading (stamped), comparing, naming and
 * locking, and "what changed since" a version of Main.
 */
import * as api from '../../shared/api/versions';
import { modelRef } from '../work/model-ref';
import { extensionFor, mimeOf } from '../file-kinds';
import type { Pos } from '../../engine';
import { clipDeep, clipText } from '../bounds';
import { HttpError } from '../errors';
import { attempt, OUTPUTS_NOT_CHECKED } from '../workflow/read-refusals';
import { requestRowKeys, rowKeysInUse } from '../workflow/comparisons';
import type { RowKey } from '../../shared/api/files';

/**
 * The row keys two versions of a file are compared by: the file's, or with `cr`, that change
 * request's (a merged one's as it was merged). A request on another file is refused.
 */
function comparedBy(wf: Workflow, fileId: number, cr: number | undefined): RowKey[] {
  if (cr === undefined) return rowKeysInUse(wf.db, fileId);
  if (wf.cr(cr).fileId !== fileId)
    throw new HttpError('invalid_request', 'That change request is on another file.', {
      fields: [{ path: 'cr', message: 'a change request on another file' }],
    });
  return requestRowKeys(wf, cr).keys;
}

const keysArg = (keys: RowKey[]) => (keys.length ? { rowKeys: keys } : {});
import { stem } from '../text';
import type { Workflow } from '../workflow';
import { FileReply, OK, RawJson, type Route, route } from './route';
import { withUsers, versionView } from './views';
import { fileAt, inWorkspace, versionAt } from './access';

export function versionRoutes(wf: Workflow): Route[] {
  return [
    route(api.getVersion, inWorkspace('read', versionAt()), ({ params }) =>
      versionView(wf.version(params.id)),
    ),

    route(api.viewVersion, inWorkspace('read', versionAt()), async ({ params }) => {
      const version = wf.version(params.id);
      const { kind } = wf.file(version.fileId);
      const model = new RawJson(await wf.modelJson(kind, modelRef(version)));
      // one branch per kind, so each reply is of one member of the union
      if (kind === 'xlsx') return { kind, version: versionView(version), model };
      return { kind, version: versionView(version), model };
    }),

    route(
      api.downloadVersion,
      inWorkspace('read', versionAt()),
      async ({ params, query, actor }) => {
        const version = wf.version(params.id);
        const file = wf.file(version.fileId);
        // every copy handed out is stamped with the version it came from; ?raw=1 sends the stored bytes
        const bytes = query.raw
          ? await wf.blobs.get(version.blob)
          : await wf.stampedDownload(version.id, actor());
        const label = version.draftId
          ? `${wf.draft(version.draftId).name} v${version.number}`
          : `v${version.number}`;
        return new FileReply(
          bytes,
          `${stem(file.name)} (${label}).${extensionFor(file.name, file.kind)}`,
          mimeOf(file.name, file.kind),
        );
      },
    ),

    route(api.getSheetWindow, inWorkspace('read', versionAt()), async ({ params, query }) => {
      const version = wf.version(params.id);
      const { kind } = wf.file(version.fileId);
      const { sheet, row = 1, rows, col = 1, cols } = query;
      const part = await wf.sheetWindow(kind, modelRef(version), { sheet, row, rows, col, cols });
      if (part.refused !== undefined) {
        if (part.refused === 'not-a-workbook')
          throw new HttpError(
            'invalid_request',
            'A document has no sheets: this is for workbooks.',
          );
        throw new HttpError('not_found', 'This version has no sheet of that name.');
      }
      const { refused: _, ...shown } = part;
      return { kind: 'xlsx' as const, version: versionView(version), ...shown };
    }),

    route(api.getCellText, inWorkspace('read', versionAt()), async ({ params, query }) => {
      const version = wf.version(params.id);
      const { kind } = wf.file(version.fileId);
      const { sheet, row, col } = query;
      const part = await wf.cellText(kind, modelRef(version), { sheet, row, col });
      if (part.refused !== undefined) {
        if (part.refused === 'not-a-workbook')
          throw new HttpError(
            'invalid_request',
            'A document has no sheets: this is for workbooks.',
          );
        throw new HttpError(
          'not_found',
          part.refused === 'no-such-sheet'
            ? 'This version has no sheet of that name.'
            : 'That cell holds nothing in this version.',
        );
      }
      const { refused: _, ...shown } = part;
      return shown;
    }),

    route(api.traceCell, inWorkspace('read', versionAt('a', 'b')), async ({ params, query }) => {
      const a = wf.version(params.a);
      const b = wf.version(params.b);
      if (a.fileId !== b.fileId)
        throw new HttpError('invalid_request', 'Versions belong to different files.');
      const file = wf.file(a.fileId);
      if (file.kind !== 'xlsx')
        throw new HttpError(
          'invalid_request',
          'A document has no formulas: this is for workbooks.',
        );
      const { cr, ...at } = query;
      const keys = comparedBy(wf, file.id, cr);
      // the key outputs in both versions, as the change request's diff places them. Where they
      // cannot be placed (a limit lowered since, a worker that stopped), the trace follows none
      // and says so: never "nothing to follow" for what was not worked out
      const placed = await attempt(
        wf.log,
        'Placing key outputs for a trace',
        OUTPUTS_NOT_CHECKED,
        async () => {
          const [inBefore, inAfter] = await Promise.all([
            wf.outputPositions(file.id, { blob: modelRef(a) }, keys),
            wf.outputPositions(file.id, { blob: modelRef(b) }, keys),
          ]);
          return inAfter.map((o, i) => ({
            id: o.id,
            label: o.label,
            after: o.pos,
            before: inBefore[i]?.pos ?? null,
          }));
        },
      );
      const outputs: Array<{ id: number; label: string; before: Pos | null; after: Pos | null }> =
        placed.ok ? placed.value : [];
      const unplaced = placed.ok
        ? undefined
        : `Which key outputs this cell feeds could not be worked out. ${placed.refusal.message}`;
      const part = await wf.traceCell({
        a: modelRef(a),
        b: modelRef(b),
        ...at,
        outputs,
        ...keysArg(keys),
      });
      if (part.noSuchSheet)
        throw new HttpError('not_found', 'The comparison has no sheet of that name on that side.');
      if (!part.trace) return { trace: unplaced ? { notice: clipText(unplaced) } : null };
      let clipped = false;
      const cut = () => {
        clipped = true;
      };
      const { movedBy, feeds } = part.trace;
      const notice = [part.trace.notice, unplaced].filter(Boolean).join(' ') || undefined;
      return {
        trace: {
          ...(movedBy
            ? {
                movedBy: clipDeep(movedBy.slice(0, api.TRACE_ENTRIES_SHOWN), cut),
                ...(movedBy.length > api.TRACE_ENTRIES_SHOWN
                  ? { movedByCount: movedBy.length }
                  : {}),
              }
            : {}),
          ...(feeds
            ? {
                feeds: clipDeep(feeds.slice(0, api.TRACE_ENTRIES_SHOWN), cut),
                ...(feeds.length > api.TRACE_ENTRIES_SHOWN ? { feedsCount: feeds.length } : {}),
              }
            : {}),
          ...(notice === undefined ? {} : { notice: clipDeep(notice, cut) }),
          ...(clipped ? { clipped: true as const } : {}),
        },
      };
    }),

    route(
      api.findInComparison,
      inWorkspace('read', versionAt('a', 'b')),
      async ({ params, query }) => {
        const a = wf.version(params.a);
        const b = wf.version(params.b);
        if (a.fileId !== b.fileId)
          throw new HttpError('invalid_request', 'Versions belong to different files.');
        if (wf.file(a.fileId).kind !== 'xlsx')
          throw new HttpError(
            'invalid_request',
            'A document has no sheets: this is for workbooks.',
          );
        // the same search, folded, is the same search, and is kept once
        const part = await wf.findInComparison({
          a: modelRef(a),
          b: modelRef(b),
          sheet: query.sheet,
          q: api.foldForFind(query.q),
          shown: api.FIND_SHOWN,
          countMost: api.FIND_COUNT_MOST,
          ...keysArg(comparedBy(wf, a.fileId, query.cr)),
        });
        if (part.noSuchSheet)
          throw new HttpError('not_found', 'The comparison has no sheet of that name.');
        const { matches, count, more } = part;
        return { matches, count, more };
      },
    ),

    route(
      api.compareVersions,
      inWorkspace('read', versionAt('a', 'b')),
      async ({ params }) => new RawJson((await wf.compareVersions(params.a, params.b)).json),
    ),

    route(api.lockVersion, inWorkspace('manage', versionAt()), (ctx) => {
      const locked = wf.lockVersion(ctx.params.id, ctx.body.name, ctx.actor());
      const file = wf.file(locked.fileId);
      ctx.audit({
        action: 'version-locked',
        target: { type: 'version', id: locked.id, label: `${file.name} v${locked.number}` },
        workspaceId: file.workspaceId,
        detail: { name: ctx.body.name },
      });
      return versionView(locked);
    }),

    route(api.tagVersion, inWorkspace('manage', versionAt()), ({ params, body, actor }) => {
      wf.tagVersion(params.id, body.tag, actor());
      return OK;
    }),

    route(api.changesSince, inWorkspace('read', fileAt()), async ({ params }) => {
      const { before, after, ...since } = await wf.changesSince(params.id, params.vid);
      return withUsers(wf, wf.file(since.to.fileId).workspaceId, {
        ...since,
        diff: new RawJson(since.diff),
        ...(before && after ? { before: new RawJson(before), after: new RawJson(after) } : {}),
        from: versionView(since.from),
        to: versionView(since.to),
      });
    }),
  ];
}
