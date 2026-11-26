import express, { type NextFunction, type Request, type Response } from 'express';
import multer from 'multer';
import { engineFor, kindFromName, type Anchor } from '../engine';
import path from 'node:path';
import { existsSync, readdirSync } from 'node:fs';
import { APP_NAME } from '../shared/glossary';
import { HttpError, type Workflow } from './workflow';
import type { Row } from './db';
import { sampleEditDocx, sampleEditXlsx } from './demo';
import { buildEvidence } from './evidence';
import { redlineDocx } from '../engine/docx/redline';

const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 100 * 1024 * 1024 } });

export function apiRouter(wf: Workflow) {
  const r = express.Router();
  const db = wf.db;
  const actor = (req: Request) => {
    const id = String(req.header('x-user-id') ?? '');
    const u = db.get('SELECT id FROM users WHERE id = ?', id) ?? db.get('SELECT id FROM users ORDER BY rowid LIMIT 1');
    return u!.id as string;
  };
  const num = (v: unknown) => {
    const n = Number(v);
    if (!Number.isInteger(n)) throw new HttpError(400, 'Bad id');
    return n;
  };
  const users = () => Object.fromEntries(db.all('SELECT * FROM users').map((u) => [u.id, u]));
  const parseEvent = (e: Row) => ({ ...e, data: e.data ? JSON.parse(e.data) : {} });

  const versionView = (v: Row | undefined) => v && ({
    id: v.id, file_id: v.file_id, number: v.number, draft_id: v.draft_id, message: v.message, author_id: v.author_id, created_at: v.created_at,
    change_request_id: v.change_request_id, source: v.source, tag: v.tag, size: v.size, original_name: v.original_name,
    write_mode: v.write_mode, locked: !!v.locked, locked_by: v.locked_by, locked_at: v.locked_at, sha256: v.blob,
  });

  const crSummaryRow = (c: Row) => {
    const { approvals, required, blockers } = wf.mergeBlockers(c.id);
    const f = wf.file(c.file_id);
    const d = wf.draft(c.draft_id);
    const comments = db.get<{ n: number }>('SELECT COUNT(*) AS n FROM comments WHERE cr_id = ?', c.id)!.n;
    const checks = wf.latestChecks(c.id, d.head_version_id);
    return {
      ...c, file: { id: f.id, name: f.name, kind: f.kind }, draft_name: d.name, approvals, required, ready: blockers.length === 0,
      comments, checks: { total: checks.length, failed: checks.filter((x) => x.status === 'failed').length },
      reviewers: db.all('SELECT user_id FROM cr_reviewers WHERE cr_id = ?', c.id).map((x) => x.user_id),
    };
  };

  async function threads(crId: number, kind: 'xlsx' | 'docx', headVersionId: number) {
    const all = db.all('SELECT * FROM comments WHERE cr_id = ? ORDER BY id', crId);
    const roots = all.filter((c) => !c.parent_id);
    const out = [];
    for (const c of roots) {
      const anchor: Anchor | null = c.anchor ? JSON.parse(c.anchor) : null;
      let mapped: Anchor | null = anchor;
      let outdated = false;
      if (anchor && c.version_id !== headVersionId) {
        try { mapped = await wf.mapAnchorToVersion(kind, c.version_id, headVersionId, anchor); } catch { mapped = null; }
        outdated = mapped === null;
      }
      out.push({
        ...c, anchor: mapped ?? anchor, originalAnchor: anchor, outdated, resolved: !!c.resolved,
        replies: all.filter((x) => x.parent_id === c.id),
      });
    }
    return out;
  }

  // ---------------------------------------------------------------- bootstrap
  r.get('/bootstrap', (_req, res) => {
    const ws = db.all('SELECT * FROM workspaces ORDER BY id').map((w) => ({
      ...w,
      files: db.get<{ n: number }>('SELECT COUNT(*) AS n FROM files WHERE workspace_id = ?', w.id)!.n,
      openRequests: db.get<{ n: number }>("SELECT COUNT(*) AS n FROM change_requests WHERE workspace_id = ? AND status = 'open'", w.id)!.n,
    }));
    res.json({ app: APP_NAME, users: db.all('SELECT * FROM users ORDER BY rowid'), workspaces: ws, storage: wf.storage.name, runner: wf.runner.name, examples: wf.kindExamples() });
  });

  // ---------------------------------------------------------------- compare two files (no workspace, nothing stored)
  r.post('/compare', upload.fields([{ name: 'a', maxCount: 1 }, { name: 'b', maxCount: 1 }]), async (req, res) => {
    const files = req.files as Record<string, Express.Multer.File[]> | undefined;
    const a = files?.a?.[0], b = files?.b?.[0];
    if (!a || !b) throw new HttpError(400, 'Choose two files to compare.');
    const ka = kindFromName(a.originalname), kb = kindFromName(b.originalname);
    if (!ka || !kb) throw new HttpError(400, 'Only .xlsx workbooks and .docx documents can be compared.');
    if (ka !== kb) throw new HttpError(400, 'Compare two workbooks or two documents, not one of each.');
    for (const f of [a, b]) {
      if (f.buffer.length < 4 || f.buffer.readUInt32LE(0) !== 0x04034b50) throw new HttpError(400, `“${f.originalname}” is not a modern Office file (old .xls/.doc and password-protected files are not supported).`);
    }
    const engine = engineFor(ka);
    const t0 = Date.now();
    let before, after;
    try { [before, after] = await Promise.all([engine.parse(a.buffer), engine.parse(b.buffer)]); }
    catch (e) { throw new HttpError(400, `Could not read the files: ${(e as Error).message}`); }
    const diff = engine.diff(before, after);
    res.json({ kind: ka, names: { a: a.originalname, b: b.originalname }, sizes: { a: a.size, b: b.size }, diff, before, after, ms: Date.now() - t0 });
  });

  r.get('/demo-files', (_req, res) => {
    const dir = path.resolve(process.cwd(), 'demo-files');
    res.json(existsSync(dir) ? readdirSync(dir).filter((f) => /\.(xlsx|docx)$/.test(f)) : []);
  });
  r.get('/demo-files/:name', (req, res) => {
    const dir = path.resolve(process.cwd(), 'demo-files');
    const name = String(req.params.name);
    if (!existsSync(dir) || !readdirSync(dir).includes(name)) throw new HttpError(404, 'No such demo file');
    res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent(name)}`);
    res.sendFile(path.join(dir, name));
  });

  // ---------------------------------------------------------------- workspaces
  r.get('/workspaces/:id', async (req, res) => {
    const w = wf.workspace(num(req.params.id));
    const files = db.all('SELECT * FROM files WHERE workspace_id = ? ORDER BY id', w.id).map((f) => {
      const v = wf.version(f.main_version_id);
      return {
        ...f, main: versionView(v),
        openRequests: db.get<{ n: number }>("SELECT COUNT(*) AS n FROM change_requests WHERE file_id = ? AND status = 'open'", f.id)!.n,
        activeDrafts: db.get<{ n: number }>("SELECT COUNT(*) AS n FROM drafts WHERE file_id = ? AND status = 'active'", f.id)!.n,
      };
    });
    const requests = [];
    for (const c of db.all('SELECT * FROM change_requests WHERE workspace_id = ? ORDER BY id DESC', w.id)) {
      const d = wf.draft(c.draft_id);
      // what kinds of change it contains (cached in the database after the first diff)
      requests.push({ ...crSummaryRow(c), diff: await wf.diffSummary(d.base_version_id, d.head_version_id) });
    }
    const activity = db.all('SELECT * FROM events WHERE workspace_id = ? ORDER BY id DESC LIMIT 40', w.id).map(parseEvent);
    res.json({ workspace: w, files, requests, activity, users: users() });
  });

  r.patch('/workspaces/:id/settings', (req, res) => {
    res.json(wf.updateWorkspaceSettings(num(req.params.id), req.body ?? {}));
  });

  r.post('/workspaces/:id/files', upload.single('file'), async (req, res) => {
    if (!req.file) throw new HttpError(400, 'Choose a file to upload.');
    const f = await wf.addFile(num(req.params.id), req.file.originalname, req.file.buffer, actor(req), String(req.body?.message || 'First version'));
    res.json(f);
  });

  // ---------------------------------------------------------------- files
  r.get('/files/:id', async (req, res) => {
    const f = wf.file(num(req.params.id));
    const w = wf.workspace(f.workspace_id);
    const versions = db.all('SELECT * FROM versions WHERE file_id = ? AND draft_id IS NULL ORDER BY number DESC', f.id).map((v) => ({
      ...versionView(v),
      cr: v.change_request_id ? (({ id, number, title, author_id }) => ({ id, number, title, author_id }))(wf.cr(v.change_request_id)) : null,
    }));
    const drafts = db.all('SELECT * FROM drafts WHERE file_id = ? ORDER BY id DESC', f.id).map((d) => {
      const cr = db.get('SELECT id, number, title, status FROM change_requests WHERE draft_id = ? ORDER BY id DESC LIMIT 1', d.id);
      const head = wf.version(d.head_version_id), base = wf.version(d.base_version_id);
      return { ...d, head: versionView(head), base: versionView(base), versions: db.get<{ n: number }>('SELECT COUNT(*) AS n FROM versions WHERE draft_id = ?', d.id)!.n, cr };
    });
    const activity = db.all('SELECT * FROM events WHERE file_id = ? ORDER BY id DESC LIMIT 40', f.id).map(parseEvent);
    const keyOutputs = f.kind === 'xlsx' ? await wf.outputValues(f.id, f.main_version_id) : [];
    res.json({ file: f, workspace: w, main: versionView(wf.version(f.main_version_id)), versions, drafts, activity, keyOutputs, users: users() });
  });

  r.get('/files/:id/blame', async (req, res) => {
    const f = wf.file(num(req.params.id));
    const anchor: Anchor = f.kind === 'xlsx'
      ? { sheet: String(req.query.sheet), r: num(req.query.r), c: num(req.query.c) }
      : { block: num(req.query.block) };
    res.json(await wf.blame(f.id, anchor));
  });

  r.post('/files/:id/key-outputs', async (req, res) => {
    const b = req.body ?? {};
    res.json(await wf.addKeyOutput(num(req.params.id), { sheet: String(b.sheet), r: num(b.r), c: num(b.c), label: String(b.label ?? '') }, actor(req)));
  });
  r.delete('/key-outputs/:id', (req, res) => {
    wf.removeKeyOutput(num(req.params.id), actor(req));
    res.json({ ok: true });
  });

  r.post('/files/:id/place', upload.single('file'), async (req, res) => {
    if (!req.file) throw new HttpError(400, 'Choose a file.');
    res.json(await wf.placeCopy(num(req.params.id), req.file.buffer, req.file.originalname));
  });
  r.post('/files/:id/place/draft', async (req, res) => {
    const b = req.body ?? {};
    const out = await wf.draftFromCopy(num(req.params.id), String(b.token ?? ''), num(b.versionId), String(b.name ?? ''), String(b.message ?? ''), String(b.originalName ?? 'returned copy'), actor(req));
    res.json({ draft: out.draft, version: versionView(out.version) });
  });

  r.post('/files/:id/drafts', (req, res) => {
    res.json(wf.startDraft(num(req.params.id), String(req.body?.name ?? ''), actor(req)));
  });

  // ---------------------------------------------------------------- drafts
  r.get('/drafts/:id', async (req, res) => {
    const d = wf.draft(num(req.params.id));
    const f = wf.file(d.file_id);
    const versions = db.all('SELECT * FROM versions WHERE draft_id = ? ORDER BY number DESC', d.id).map(versionView);
    const cr = db.get('SELECT * FROM change_requests WHERE draft_id = ? ORDER BY id DESC LIMIT 1', d.id);
    let summary = 'No changes yet';
    if (d.head_version_id !== d.base_version_id) summary = (await wf.compareVersions(d.base_version_id, d.head_version_id)).summary;
    const main = wf.version(f.main_version_id);
    let impact = null;
    if (f.kind === 'xlsx' && d.head_version_id !== d.base_version_id && wf.keyOutputs(f.id).length) {
      const [mb, mh] = await Promise.all([wf.model('xlsx', wf.version(d.base_version_id).blob), wf.model('xlsx', wf.version(d.head_version_id).blob)]);
      impact = { mode: 'draft', from: `Starting point (Main v${wf.version(d.base_version_id).number})`, to: 'this draft', rows: await wf.outputImpact(f.id, mb, mh), note: null };
    }
    res.json({
      impact,
      draft: d, file: f, workspace: wf.workspace(f.workspace_id), versions, base: versionView(wf.version(d.base_version_id)),
      head: versionView(wf.version(d.head_version_id)), cr: cr ?? null, summary,
      mainMoved: main.id !== d.base_version_id, mainVersion: versionView(main), users: users(),
    });
  });

  r.post('/drafts/:id/versions', upload.single('file'), async (req, res) => {
    if (!req.file) throw new HttpError(400, 'Choose a file to upload.');
    const v = await wf.addDraftVersion(num(req.params.id), req.file.buffer, String(req.body?.message ?? ''), actor(req), 'upload', req.file.originalname);
    res.json(v);
  });

  r.post('/drafts/:id/edits', async (req, res) => {
    res.json(await wf.editDraft(num(req.params.id), req.body?.edits ?? [], String(req.body?.message ?? ''), actor(req)));
  });

  r.post('/drafts/:id/doc-edits', async (req, res) => {
    res.json(await wf.editDocDraft(num(req.params.id), req.body?.blocks ?? [], String(req.body?.message ?? ''), actor(req)));
  });

  // demo helper: the latest draft version with a few realistic edits, as if edited in Office
  r.get('/drafts/:id/sample-edit', async (req, res) => {
    const d = wf.draft(num(req.params.id));
    const f = wf.file(d.file_id);
    // as if downloaded (stamped) and then edited in Office
    const buf = await wf.stampedDownload(d.head_version_id, actor(req));
    let out: Buffer;
    try { out = f.kind === 'xlsx' ? await sampleEditXlsx(buf, { mistake: req.query.mistake === '1' }) : await sampleEditDocx(buf); }
    catch (e) { throw new HttpError(400, (e as Error).message); }
    const stem = f.name.replace(/\.(xlsx|docx)$/i, '');
    res.setHeader('Content-Type', engineFor(f.kind).mime);
    res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent(`${stem} - edited.${f.kind}`)}`);
    res.send(out);
  });

  r.post('/drafts/:id/close', (req, res) => {
    wf.closeDraft(num(req.params.id), actor(req));
    res.json({ ok: true });
  });

  r.post('/drafts/:id/change-request', async (req, res) => {
    const b = req.body ?? {};
    res.json(await wf.openChangeRequest(num(req.params.id), String(b.title ?? ''), String(b.description ?? ''), b.reviewers ?? [], actor(req)));
  });

  // ---------------------------------------------------------------- versions
  r.get('/versions/:id/view', async (req, res) => {
    const v = wf.version(num(req.params.id));
    const f = wf.file(v.file_id);
    res.json({ kind: f.kind, version: versionView(v), model: await wf.model(f.kind, v.blob) });
  });

  r.get('/versions/:id/download', async (req, res) => {
    const v = wf.version(num(req.params.id));
    const f = wf.file(v.file_id);
    // every copy handed out is stamped with the version it came from (?raw=1: the exact stored bytes)
    const buf = req.query.raw ? await wf.storage.get(v.blob) : await wf.stampedDownload(v.id, actor(req));
    const stem = f.name.replace(/\.(xlsx|docx)$/i, '');
    let label = `v${v.number}`;
    if (v.draft_id) label = `${wf.draft(v.draft_id).name} v${v.number}`;
    const name = `${stem} (${label}).${f.kind}`.replace(/[/\\?%*:|"<>]/g, '-');
    res.setHeader('Content-Type', engineFor(f.kind).mime);
    res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent(name)}`);
    res.send(buf);
  });

  r.get('/versions/:a/compare/:b', async (req, res) => {
    res.json(await wf.compareVersions(num(req.params.a), num(req.params.b)));
  });

  r.post('/versions/:id/lock', (req, res) => {
    res.json(versionView(wf.lockVersion(num(req.params.id), String(req.body?.name ?? ''), actor(req))));
  });

  r.get('/files/:id/since/:vid', async (req, res) => {
    const s = await wf.changesSince(num(req.params.id), num(req.params.vid));
    res.json({ ...s, from: versionView(s.from), to: versionView(s.to), users: users() });
  });

  r.post('/versions/:id/tag', (req, res) => {
    wf.tagVersion(num(req.params.id), String(req.body?.tag ?? ''), actor(req));
    res.json({ ok: true });
  });

  // ---------------------------------------------------------------- change requests
  r.get('/change-requests/:id', async (req, res) => {
    const cr = wf.cr(num(req.params.id));
    const d = wf.draft(cr.draft_id);
    const f = wf.file(cr.file_id);
    const w = wf.workspace(cr.workspace_id);
    const latest = wf.reviewState(cr.id);
    const reviewerIds = new Set(db.all('SELECT user_id FROM cr_reviewers WHERE cr_id = ?', cr.id).map((x) => x.user_id));
    for (const k of latest.keys()) reviewerIds.add(k);
    const ruleNow = cr.status === 'open' ? await wf.impactRule(cr.id) : null;
    if (ruleNow?.applies && ruleNow.triggered.length) reviewerIds.add(ruleNow.approver);
    const reviewers = [...reviewerIds].map((id) => {
      const rv = latest.get(id);
      const stale = !!rv && rv.state === 'approved' && !rv.dismissed && rv.version_id !== d.head_version_id;
      return {
        user_id: id, state: rv ? (rv.dismissed ? 'dismissed' : rv.state) : 'pending', at: rv?.created_at ?? null, body: rv?.body ?? '',
        requiredByRule: !!(ruleNow?.applies && ruleNow.triggered.length && ruleNow.approver === id),
        version_number: rv ? wf.version(rv.version_id).number : null, version_sha: rv?.version_sha ?? null, stale, dismissed_reason: rv?.dismissed_reason ?? null,
      };
    });
    const { blockers, approvals, required, rule } = await wf.allBlockers(cr.id);
    const impact = await wf.crImpact(cr.id);
    const timeline = db.all('SELECT * FROM events WHERE cr_id = ? ORDER BY id', cr.id).map(parseEvent);
    const versions = db.all('SELECT * FROM versions WHERE draft_id = ? ORDER BY number', d.id).map(versionView);
    const head = wf.version(d.head_version_id), base = wf.version(d.base_version_id), main = wf.version(f.main_version_id);
    const diff = await wf.compareVersions(base.id, head.id);
    let merge: Record<string, unknown> = { mainMoved: main.id !== base.id, conflicts: 0, mainVersionsSince: 0 };
    if (cr.status === 'open') {
      const m = await wf.computeMerge(cr.id);
      merge = {
        mainMoved: m.mainMoved, conflicts: m.conflicts.length,
        mainVersionsSince: db.get<{ n: number }>('SELECT COUNT(*) AS n FROM versions WHERE file_id = ? AND draft_id IS NULL AND number > ?', f.id, base.number)!.n,
      };
    }
    res.json({
      cr, file: f, workspace: w, draft: d, base: versionView(base), head: versionView(head), main: versionView(main),
      mergedVersion: cr.merge_version_id ? versionView(wf.version(cr.merge_version_id)) : null,
      writerPlan: cr.status === 'open' ? await wf.plannedWriter(cr.id) : null,
      interactions: cr.status === 'open' && f.kind === 'xlsx' ? await wf.interactions(cr.id) : null,
      mergeRecord: (() => {
        const mg = db.get('SELECT * FROM merges WHERE cr_id = ? ORDER BY id DESC LIMIT 1', cr.id);
        return mg ? { ...mg, decisions: JSON.parse(mg.decisions ?? '[]'), self_check: JSON.parse(mg.self_check ?? 'null'), notices: JSON.parse(mg.notices ?? '[]') } : null;
      })(),
      reviewers, approvals, required, blockers, rule, impact, checks: wf.latestChecks(cr.id, head.id), requireChecks: !!w.require_checks,
      timeline, versions, summary: diff.summary, counts: diff.counts, merge,
      threads: await threads(cr.id, f.kind, head.id), users: users(),
    });
  });

  r.get('/change-requests/:id/diff', async (req, res) => {
    const cr = wf.cr(num(req.params.id));
    const d = wf.draft(cr.draft_id);
    const f = wf.file(cr.file_id);
    const fromId = req.query.from ? num(req.query.from) : d.base_version_id;
    const toId = req.query.to ? num(req.query.to) : d.head_version_id;
    const diff = await wf.compareVersions(fromId, toId);
    const [from, to] = [wf.version(fromId), wf.version(toId)];
    const [mFrom, mTo] = await Promise.all([wf.model(f.kind, from.blob), wf.model(f.kind, to.blob)]);
    res.json({
      kind: f.kind, diff, from: versionView(from), to: versionView(to), before: mFrom, after: mTo,
      threads: await threads(cr.id, f.kind, d.head_version_id), users: users(),
    });
  });

  // a standard Word redline (tracked changes) of a document change request
  r.get('/change-requests/:id/redline', async (req, res) => {
    const cr = wf.cr(num(req.params.id));
    const f = wf.file(cr.file_id);
    if (f.kind !== 'docx') throw new HttpError(400, 'Redlines are for documents.');
    const d = wf.draft(cr.draft_id);
    const base = wf.version(d.base_version_id), head = wf.version(d.head_version_id);
    const buf = await redlineDocx(await wf.storage.get(base.blob), await wf.storage.get(head.blob), wf.user(cr.author_id).name, new Date(head.created_at));
    const name = `${f.name.replace(/\.docx$/i, '')} - redline #${cr.number}.docx`.replace(/[/\\?%*:|"<>]/g, '-');
    res.setHeader('Content-Type', engineFor('docx').mime);
    res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent(name)}`);
    res.send(buf);
  });

  r.get('/change-requests/:id/evidence', async (req, res) => {
    const id = num(req.params.id);
    const ev = await buildEvidence(wf, id, actor(req));
    if (req.query.download) {
      const name = `Evidence - change request ${ev.changeRequest.number} - ${ev.changeRequest.title}`.replace(/[/\\?%*:|"<>]/g, '-').slice(0, 120);
      res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent(name)}.json`);
      res.setHeader('Content-Type', 'application/json');
      return res.send(JSON.stringify(ev, null, 2));
    }
    res.json(ev);
  });

  r.post('/change-requests/:id/comments', (req, res) => {
    const b = req.body ?? {};
    res.json(wf.addComment(num(req.params.id), String(b.body ?? ''), b.anchor ?? null, b.parentId ? num(b.parentId) : null, actor(req)));
  });

  r.post('/comments/:id/resolve', (req, res) => {
    wf.resolveComment(num(req.params.id), req.body?.resolved !== false, actor(req));
    res.json({ ok: true });
  });

  r.post('/change-requests/:id/reviews', async (req, res) => {
    const state = req.body?.state === 'changes_requested' ? 'changes_requested' : 'approved';
    await wf.review(num(req.params.id), state, String(req.body?.body ?? ''), actor(req));
    res.json({ ok: true });
  });

  r.put('/change-requests/:id/reviewers', (req, res) => {
    wf.setReviewers(num(req.params.id), req.body?.reviewers ?? [], actor(req));
    res.json({ ok: true });
  });

  r.post('/change-requests/:id/rerun-checks', async (req, res) => {
    await wf.runChecks(num(req.params.id));
    res.json({ ok: true });
  });

  r.post('/change-requests/:id/merge-preview', async (req, res) => {
    const id = num(req.params.id);
    const m = await wf.computeMerge(id, req.body?.resolutions ?? {});
    const resolutions = req.body?.resolutions ?? {};
    const impact = await wf.crImpact(id, resolutions);
    const writer = m.unresolved.length === 0 ? await wf.plannedWriter(id, resolutions) : null;
    const interactions = wf.file(wf.cr(id).file_id).kind === 'xlsx' ? await wf.interactions(id, resolutions) : null;
    res.json({ mainMoved: m.mainMoved, conflicts: m.conflicts, unresolved: m.unresolved.length, stats: m.stats, impact, writer, interactions, ...(await wf.allBlockers(id, resolutions)) });
  });

  r.post('/change-requests/:id/merge', async (req, res) => {
    const v = await wf.merge(num(req.params.id), req.body?.resolutions ?? {}, actor(req));
    res.json(versionView(v));
  });

  r.post('/change-requests/:id/close', (req, res) => {
    wf.closeChangeRequest(num(req.params.id), actor(req));
    res.json({ ok: true });
  });
  r.post('/change-requests/:id/reopen', (req, res) => {
    wf.closeChangeRequest(num(req.params.id), actor(req), true);
    res.json({ ok: true });
  });

  r.use((err: unknown, _req: Request, res: Response, _next: NextFunction) => {
    if (err instanceof HttpError) return res.status(err.status).json({ error: err.message, ...err.extra });
    console.error(err);
    res.status(500).json({ error: (err as Error).message ?? 'Unexpected error' });
  });
  return r;
}
