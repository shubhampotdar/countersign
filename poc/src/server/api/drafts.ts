/**
 * Routes for drafts: the draft page, adding versions (upload or in-browser
 * edits), the demo's "edited in Office" sample, closing, and opening a
 * change request.
 */
import type { Router } from 'express';
import { engineFor } from '../../engine';
import { sampleEditDocx, sampleEditXlsx } from '../demo';
import { HttpError, messageOf } from '../errors';
import type { ChangeRequestRow, VersionRow } from '../rows';
import type { ImpactReport, Workflow } from '../workflow';
import {
  actorOf,
  bodyOf,
  cellEdits,
  id,
  paragraphEdits,
  sendDownload,
  stem,
  text,
  textList,
  upload,
} from './http';
import { usersById, versionView } from './views';

export function draftRoutes(r: Router, wf: Workflow): void {
  const { db } = wf;

  r.get('/drafts/:id', async (req, res) => {
    const draft = wf.draft(id(req.params.id));
    const file = wf.file(draft.file_id);
    const versions = db
      .all<VersionRow>('SELECT * FROM versions WHERE draft_id = ? ORDER BY number DESC', draft.id)
      .map(versionView);
    const cr = db.get<ChangeRequestRow>(
      'SELECT * FROM change_requests WHERE draft_id = ? ORDER BY id DESC LIMIT 1',
      draft.id,
    );
    const { summary, counts } = await wf.diffSummary(draft.base_version_id, draft.head_version_id);
    const base = wf.version(draft.base_version_id);
    const head = wf.version(draft.head_version_id);
    const main = wf.version(file.main_version_id);
    let impact: ImpactReport | null = null;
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
    res.json({
      impact,
      draft,
      file,
      workspace: wf.workspace(file.workspace_id),
      versions,
      base: versionView(base),
      head: versionView(head),
      cr: cr ?? null,
      summary,
      counts,
      mainMoved: main.id !== draft.base_version_id,
      mainVersion: versionView(main),
      users: usersById(wf),
    });
  });

  r.post('/drafts/:id/versions', upload.single('file'), async (req, res) => {
    if (!req.file) throw new HttpError(400, 'Choose a file to upload.');
    const version = await wf.addDraftVersion(
      id(req.params.id),
      req.file.buffer,
      text(bodyOf(req), 'message'),
      actorOf(db, req),
      'upload',
      req.file.originalname,
    );
    res.json(version);
  });

  r.post('/drafts/:id/edits', async (req, res) => {
    const body = bodyOf(req);
    const version = await wf.editDraft(
      id(req.params.id),
      cellEdits(body),
      text(body, 'message'),
      actorOf(db, req),
    );
    res.json(version);
  });

  r.post('/drafts/:id/doc-edits', async (req, res) => {
    const body = bodyOf(req);
    const version = await wf.editDocDraft(
      id(req.params.id),
      paragraphEdits(body),
      text(body, 'message'),
      actorOf(db, req),
    );
    res.json(version);
  });

  // demo helper: the draft's latest version, downloaded (stamped) and edited as if in Office
  r.get('/drafts/:id/sample-edit', async (req, res) => {
    const draft = wf.draft(id(req.params.id));
    const file = wf.file(draft.file_id);
    const downloaded = await wf.stampedDownload(draft.head_version_id, actorOf(db, req));
    let edited: Buffer;
    try {
      edited =
        file.kind === 'xlsx'
          ? await sampleEditXlsx(downloaded, { mistake: req.query.mistake === '1' })
          : await sampleEditDocx(downloaded);
    } catch (e) {
      // the sample edit only knows the layout of the seeded files
      throw new HttpError(400, messageOf(e));
    }
    const name = `${stem(file.name)} - edited.${file.kind}`;
    sendDownload(res, edited, name, engineFor(file.kind).mime);
  });

  r.post('/drafts/:id/close', (req, res) => {
    wf.closeDraft(id(req.params.id), actorOf(db, req));
    res.json({ ok: true });
  });

  r.post('/drafts/:id/change-request', async (req, res) => {
    const body = bodyOf(req);
    const cr = await wf.openChangeRequest(
      id(req.params.id),
      text(body, 'title'),
      text(body, 'description'),
      textList(body, 'reviewers'),
      actorOf(db, req),
    );
    res.json(cr);
  });
}
