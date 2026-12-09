/**
 * Routes for versions: viewing, downloading (stamped), comparing, naming and
 * locking, and "what changed since" a version of Main.
 */
import type { Router } from 'express';
import { engineFor } from '../../engine';
import type { Workflow } from '../workflow';
import { actorOf, bodyOf, id, sendDownload, stem, text } from './http';
import { usersById, versionView } from './views';

export function versionRoutes(r: Router, wf: Workflow): void {
  const { db } = wf;

  r.get('/versions/:id/view', async (req, res) => {
    const version = wf.version(id(req.params.id));
    const file = wf.file(version.file_id);
    const model = await wf.model(file.kind, version.blob);
    res.json({ kind: file.kind, version: versionView(version), model });
  });

  r.get('/versions/:id/download', async (req, res) => {
    const version = wf.version(id(req.params.id));
    const file = wf.file(version.file_id);
    // every copy handed out is stamped with the version it came from; ?raw=1 sends the stored bytes
    const buf = req.query.raw
      ? await wf.storage.get(version.blob)
      : await wf.stampedDownload(version.id, actorOf(db, req));
    const label = version.draft_id
      ? `${wf.draft(version.draft_id).name} v${version.number}`
      : `v${version.number}`;
    sendDownload(res, buf, `${stem(file.name)} (${label}).${file.kind}`, engineFor(file.kind).mime);
  });

  r.get('/versions/:a/compare/:b', async (req, res) => {
    res.json(await wf.compareVersions(id(req.params.a), id(req.params.b)));
  });

  r.post('/versions/:id/lock', (req, res) => {
    const version = wf.lockVersion(id(req.params.id), text(bodyOf(req), 'name'), actorOf(db, req));
    res.json(versionView(version));
  });

  r.post('/versions/:id/tag', (req, res) => {
    wf.tagVersion(id(req.params.id), text(bodyOf(req), 'tag'), actorOf(db, req));
    res.json({ ok: true });
  });

  r.get('/files/:id/since/:vid', async (req, res) => {
    const since = await wf.changesSince(id(req.params.id), id(req.params.vid, 'version'));
    res.json({
      ...since,
      from: versionView(since.from),
      to: versionView(since.to),
      users: usersById(wf),
    });
  });
}
