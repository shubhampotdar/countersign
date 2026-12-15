/**
 * Routes for versions: viewing, downloading (stamped), comparing, naming and
 * locking, and "what changed since" a version of Main.
 */
import * as api from '../../shared/api/versions';
import { modelRef } from '../work/model-ref';
import { extensionFor, mimeOf } from '../file-kinds';
import { stem } from '../text';
import type { Workflow } from '../workflow';
import { FileReply, OK, RawJson, type Route, route } from './route';
import { withUsers, versionView } from './views';
import { fileAt, inWorkspace, versionAt } from './access';

export function versionRoutes(wf: Workflow): Route[] {
  return [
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
      const since = await wf.changesSince(params.id, params.vid);
      return withUsers(wf, wf.file(since.to.fileId).workspaceId, {
        ...since,
        diff: new RawJson(since.diff),
        before: new RawJson(since.before),
        after: new RawJson(since.after),
        from: versionView(since.from),
        to: versionView(since.to),
      });
    }),
  ];
}
