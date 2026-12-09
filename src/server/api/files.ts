/**
 * Routes for a file: its page (Main's history, drafts, activity, key
 * outputs), blame, key outputs, returned copies, and starting a draft.
 */
import type { Router } from 'express';
import type { Anchor } from '../../engine';
import { HttpError } from '../errors';
import type { DraftRow, EventRow, VersionRow } from '../rows';
import type { Workflow } from '../workflow';
import { actorOf, bodyOf, id, integer, text, upload } from './http';
import { eventView, usersById, versionView } from './views';

/** Events shown in a file's activity feed. */
const ACTIVITY_LIMIT = 40;

export function fileRoutes(r: Router, wf: Workflow): void {
  const { db } = wf;

  r.get('/files/:id', async (req, res) => {
    const file = wf.file(id(req.params.id));
    const mainVersions = db.all<VersionRow>(
      'SELECT * FROM versions WHERE file_id = ? AND draft_id IS NULL ORDER BY number DESC',
      file.id,
    );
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
    const drafts = db
      .all<DraftRow>('SELECT * FROM drafts WHERE file_id = ? ORDER BY id DESC', file.id)
      .map((d) => ({
        ...d,
        head: versionView(wf.version(d.head_version_id)),
        base: versionView(wf.version(d.base_version_id)),
        versions: db.scalar('SELECT COUNT(*) AS n FROM versions WHERE draft_id = ?', d.id),
        cr: db.get(
          'SELECT id, number, title, status FROM change_requests WHERE draft_id = ? ORDER BY id DESC LIMIT 1',
          d.id,
        ),
      }));
    const activity = db
      .all<EventRow>(
        'SELECT * FROM events WHERE file_id = ? ORDER BY id DESC LIMIT ?',
        file.id,
        ACTIVITY_LIMIT,
      )
      .map(eventView);
    const keyOutputs =
      file.kind === 'xlsx' ? await wf.outputValues(file.id, file.main_version_id) : [];
    res.json({
      file,
      workspace: wf.workspace(file.workspace_id),
      main: versionView(wf.version(file.main_version_id)),
      versions,
      drafts,
      activity,
      keyOutputs,
      users: usersById(wf),
    });
  });

  r.get('/files/:id/blame', async (req, res) => {
    const file = wf.file(id(req.params.id));
    const q = req.query;
    const anchor: Anchor =
      file.kind === 'xlsx'
        ? { sheet: String(q.sheet ?? ''), r: id(q.r, 'row'), c: id(q.c, 'column') }
        : { block: integer(q.block, 'paragraph') };
    res.json(await wf.blame(file.id, anchor));
  });

  r.post('/files/:id/key-outputs', async (req, res) => {
    const body = bodyOf(req);
    const output = {
      sheet: text(body, 'sheet'),
      r: id(body.r, 'row'),
      c: id(body.c, 'column'),
      label: text(body, 'label'),
    };
    res.json(await wf.addKeyOutput(id(req.params.id), output, actorOf(db, req)));
  });

  r.delete('/key-outputs/:id', (req, res) => {
    wf.removeKeyOutput(id(req.params.id), actorOf(db, req));
    res.json({ ok: true });
  });

  // "Where does this copy belong?": find the version a returned copy was based on
  r.post('/files/:id/place', upload.single('file'), async (req, res) => {
    if (!req.file) throw new HttpError(400, 'Choose a file.');
    res.json(await wf.placeCopy(id(req.params.id), req.file.buffer, req.file.originalname));
  });

  r.post('/files/:id/place/draft', async (req, res) => {
    const body = bodyOf(req);
    const out = await wf.draftFromCopy(
      id(req.params.id),
      text(body, 'token'),
      id(body.versionId, 'version'),
      text(body, 'name'),
      text(body, 'message'),
      text(body, 'originalName', 'returned copy'),
      actorOf(db, req),
    );
    res.json({ draft: out.draft, version: versionView(out.version) });
  });

  r.post('/files/:id/drafts', (req, res) => {
    res.json(wf.startDraft(id(req.params.id), text(bodyOf(req), 'name'), actorOf(db, req)));
  });
}
