/**
 * Routes for the app shell (users, workspaces, examples), comparing two
 * uploaded files without storing them, the demo files, and workspaces.
 */
import { existsSync, readdirSync } from 'node:fs';
import path from 'node:path';
import type { Router } from 'express';
import { engineFor, kindFromName } from '../../engine';
import { APP_NAME } from '../../shared/glossary';
import { HttpError, messageOf } from '../errors';
import type { ChangeRequestRow, EventRow, FileRow, UserRow, WorkspaceRow } from '../rows';
import type { Workflow } from '../workflow';
import { looksLikeOfficeFile } from '../workflow/files';
import { actorOf, attachment, bodyOf, id, text, upload, workspaceSettings } from './http';
import { crSummary, eventView, usersById, versionView } from './views';

/** Sample files a visitor can download, edit and upload again: the committed examples/ folder. */
const DEMO_FILES_DIR = path.resolve(process.cwd(), 'examples');
const DEMO_FILE = /\.(xlsx|docx)$/;
/** Events shown in a workspace's activity feed. */
const ACTIVITY_LIMIT = 40;

function demoFiles(): string[] {
  return existsSync(DEMO_FILES_DIR)
    ? readdirSync(DEMO_FILES_DIR).filter((name) => DEMO_FILE.test(name))
    : [];
}

export function workspaceRoutes(r: Router, wf: Workflow): void {
  const { db } = wf;

  r.get('/bootstrap', (_req, res) => {
    const workspaces = db.all<WorkspaceRow>('SELECT * FROM workspaces ORDER BY id').map((w) => ({
      ...w,
      files: db.scalar('SELECT COUNT(*) AS n FROM files WHERE workspace_id = ?', w.id),
      openRequests: db.scalar(
        "SELECT COUNT(*) AS n FROM change_requests WHERE workspace_id = ? AND status = 'open'",
        w.id,
      ),
    }));
    res.json({
      app: APP_NAME,
      users: db.all<UserRow>('SELECT * FROM users ORDER BY rowid'),
      workspaces,
      storage: wf.storage.name,
      runner: wf.runner.name,
      examples: wf.kindExamples(),
    });
  });

  // compare any two files: nothing is stored
  r.post(
    '/compare',
    upload.fields([
      { name: 'a', maxCount: 1 },
      { name: 'b', maxCount: 1 },
    ]),
    async (req, res) => {
      const files = req.files && !Array.isArray(req.files) ? req.files : {};
      const a = files.a?.[0];
      const b = files.b?.[0];
      if (!a || !b) throw new HttpError(400, 'Choose two files to compare.');
      const kind = kindFromName(a.originalname);
      const kindB = kindFromName(b.originalname);
      if (!kind || !kindB)
        throw new HttpError(400, 'Only .xlsx workbooks and .docx documents can be compared.');
      if (kind !== kindB)
        throw new HttpError(400, 'Compare two workbooks or two documents, not one of each.');
      for (const f of [a, b]) {
        if (!looksLikeOfficeFile(f.buffer))
          throw new HttpError(
            400,
            `“${f.originalname}” is not a modern Office file (old .xls/.doc and password-protected files are not supported).`,
          );
      }
      const engine = engineFor(kind);
      const started = Date.now();
      const [before, after] = await Promise.all([
        engine.parse(a.buffer),
        engine.parse(b.buffer),
      ]).catch((e: unknown) => {
        throw new HttpError(400, `Could not read the files: ${messageOf(e)}`);
      });
      res.json({
        kind,
        names: { a: a.originalname, b: b.originalname },
        sizes: { a: a.size, b: b.size },
        diff: engine.diff(before, after),
        before,
        after,
        ms: Date.now() - started,
      });
    },
  );

  r.get('/demo-files', (_req, res) => {
    res.json(demoFiles());
  });

  r.get('/demo-files/:name', (req, res, next) => {
    const name = req.params.name;
    // only names from the listing, so the path cannot leave the folder
    if (!demoFiles().includes(name)) throw new HttpError(404, 'No such demo file');
    res.setHeader('Content-Disposition', attachment(name));
    res.sendFile(name, { root: DEMO_FILES_DIR }, (err) => {
      if (err) next(err);
    });
  });

  r.get('/workspaces/:id', async (req, res) => {
    const workspace = wf.workspace(id(req.params.id));
    const files = db
      .all<FileRow>('SELECT * FROM files WHERE workspace_id = ? ORDER BY id', workspace.id)
      .map((f) => ({
        ...f,
        main: versionView(wf.version(f.main_version_id)),
        openRequests: db.scalar(
          "SELECT COUNT(*) AS n FROM change_requests WHERE file_id = ? AND status = 'open'",
          f.id,
        ),
        activeDrafts: db.scalar(
          "SELECT COUNT(*) AS n FROM drafts WHERE file_id = ? AND status = 'active'",
          f.id,
        ),
      }));
    const requests = [];
    const crs = db.all<ChangeRequestRow>(
      'SELECT * FROM change_requests WHERE workspace_id = ? ORDER BY id DESC',
      workspace.id,
    );
    for (const cr of crs) {
      const draft = wf.draft(cr.draft_id);
      // what kinds of change it contains (stored after the first diff, so this rarely parses a file)
      const diff = await wf.diffSummary(draft.base_version_id, draft.head_version_id);
      requests.push({ ...crSummary(wf, cr), diff });
    }
    const activity = db
      .all<EventRow>(
        'SELECT * FROM events WHERE workspace_id = ? ORDER BY id DESC LIMIT ?',
        workspace.id,
        ACTIVITY_LIMIT,
      )
      .map(eventView);
    res.json({ workspace, files, requests, activity, users: usersById(wf) });
  });

  r.patch('/workspaces/:id/settings', (req, res) => {
    res.json(wf.updateWorkspaceSettings(id(req.params.id), workspaceSettings(bodyOf(req))));
  });

  r.post('/workspaces/:id/files', upload.single('file'), async (req, res) => {
    if (!req.file) throw new HttpError(400, 'Choose a file to upload.');
    const file = await wf.addFile(
      id(req.params.id),
      req.file.originalname,
      req.file.buffer,
      actorOf(db, req),
      text(bodyOf(req), 'message', 'First version'),
    );
    res.json(file);
  });
}
