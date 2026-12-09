/**
 * Routes for versions: viewing, downloading (stamped), comparing, naming and
 * locking, and "what changed since" a version of Main.
 */
import { engineFor } from '../../engine';
import * as api from '../../shared/api/versions';
import { stem } from '../text';
import type { Workflow } from '../workflow';
import { FileReply, OK, type Route, route } from './route';
import { usersById, versionView } from './views';

export function versionRoutes(wf: Workflow): Route[] {
  return [
    route(api.viewVersion, async ({ params }) => {
      const version = wf.version(params.id);
      const file = wf.file(version.file_id);
      if (file.kind === 'xlsx')
        return {
          kind: file.kind,
          version: versionView(version),
          model: await wf.model('xlsx', version.blob),
        };
      return {
        kind: file.kind,
        version: versionView(version),
        model: await wf.model('docx', version.blob),
      };
    }),

    route(api.downloadVersion, async ({ params, query, actor }) => {
      const version = wf.version(params.id);
      const file = wf.file(version.file_id);
      // every copy handed out is stamped with the version it came from; ?raw=1 sends the stored bytes
      const bytes = query.raw
        ? await wf.blobs.get(version.blob)
        : await wf.stampedDownload(version.id, actor());
      const label = version.draft_id
        ? `${wf.draft(version.draft_id).name} v${version.number}`
        : `v${version.number}`;
      return new FileReply(
        bytes,
        `${stem(file.name)} (${label}).${file.kind}`,
        engineFor(file.kind).mime,
      );
    }),

    route(api.compareVersions, ({ params }) => wf.compareVersions(params.a, params.b)),

    route(api.lockVersion, ({ params, body, actor }) =>
      versionView(wf.lockVersion(params.id, body.name, actor())),
    ),

    route(api.tagVersion, ({ params, body, actor }) => {
      wf.tagVersion(params.id, body.tag, actor());
      return OK;
    }),

    route(api.changesSince, async ({ params }) => {
      const since = await wf.changesSince(params.id, params.vid);
      return {
        ...since,
        from: versionView(since.from),
        to: versionView(since.to),
        users: usersById(wf),
      };
    }),
  ];
}
