/**
 * Routes for change requests: the page, the Changes view, the Word redline,
 * the evidence pack, comments, reviews, reviewers, checks, the merge preview
 * and the merge itself, closing and reopening.
 */
import type { Router } from 'express';
import { engineFor, redlineDocx } from '../../engine';
import { buildEvidence } from '../evidence';
import { HttpError } from '../errors';
import type { ChangeRequestRow, EventRow, MergeRow, VersionRow } from '../rows';
import type { Workflow } from '../workflow';
import type { ImpactRuleStatus } from '../workflow/merge-rules';
import { actorOf, anchor, bodyOf, id, resolutions, sendDownload, text, textList } from './http';
import { eventView, threads, usersById, versionView } from './views';

/** Long titles are cut so the evidence file name stays usable. */
const EVIDENCE_NAME_LENGTH = 120;

/** Everyone whose review the page lists, with the state of their latest review. */
function reviewerRows(wf: Workflow, cr: ChangeRequestRow, rule: ImpactRuleStatus | null) {
  const latest = wf.reviewState(cr.id);
  const headVersionId = wf.draft(cr.draft_id).head_version_id;
  const requested = wf.db.all<{ user_id: string }>(
    'SELECT user_id FROM cr_reviewers WHERE cr_id = ?',
    cr.id,
  );
  const ids = new Set(requested.map((r) => r.user_id));
  for (const userId of latest.keys()) ids.add(userId);
  const ruleNeedsApprover = !!rule?.applies && rule.triggered.length > 0;
  if (rule && ruleNeedsApprover) ids.add(rule.approver);
  return [...ids].map((userId) => {
    const review = latest.get(userId);
    const stale =
      !!review &&
      review.state === 'approved' &&
      !review.dismissed &&
      review.version_id !== headVersionId;
    let state = 'pending';
    if (review) state = review.dismissed ? 'dismissed' : review.state;
    return {
      user_id: userId,
      state,
      at: review?.created_at ?? null,
      body: review?.body ?? '',
      requiredByRule: ruleNeedsApprover && rule?.approver === userId,
      version_number: review ? wf.version(review.version_id).number : null,
      version_sha: review?.version_sha ?? null,
      stale,
      dismissed_reason: review?.dismissed_reason ?? null,
    };
  });
}

/** The latest merge attempt, with its JSON columns parsed. */
function mergeRecord(wf: Workflow, crId: number) {
  const record = wf.db.get<MergeRow>(
    'SELECT * FROM merges WHERE cr_id = ? ORDER BY id DESC LIMIT 1',
    crId,
  );
  if (!record) return null;
  return {
    ...record,
    decisions: JSON.parse(record.decisions ?? '[]'),
    self_check: JSON.parse(record.self_check ?? 'null'),
    notices: JSON.parse(record.notices ?? '[]'),
  };
}

export function changeRequestRoutes(r: Router, wf: Workflow): void {
  const { db } = wf;

  r.get('/change-requests/:id', async (req, res) => {
    const cr = wf.cr(id(req.params.id));
    const draft = wf.draft(cr.draft_id);
    const file = wf.file(cr.file_id);
    const workspace = wf.workspace(cr.workspace_id);
    const isOpen = cr.status === 'open';
    const ruleNow = isOpen ? await wf.impactRule(cr.id) : null;
    const reviewers = reviewerRows(wf, cr, ruleNow);
    const { blockers, approvals, required, rule } = await wf.allBlockers(cr.id);
    const impact = await wf.crImpact(cr.id);
    const timeline = db
      .all<EventRow>('SELECT * FROM events WHERE cr_id = ? ORDER BY id', cr.id)
      .map(eventView);
    const versions = db
      .all<VersionRow>('SELECT * FROM versions WHERE draft_id = ? ORDER BY number', draft.id)
      .map(versionView);
    const head = wf.version(draft.head_version_id);
    const base = wf.version(draft.base_version_id);
    const main = wf.version(file.main_version_id);
    const diff = await wf.compareVersions(base.id, head.id);
    let merge = { mainMoved: main.id !== base.id, conflicts: 0, mainVersionsSince: 0 };
    if (isOpen) {
      const plan = await wf.computeMerge(cr.id);
      merge = {
        mainMoved: plan.mainMoved,
        conflicts: plan.conflicts.length,
        mainVersionsSince: db.scalar(
          'SELECT COUNT(*) AS n FROM versions WHERE file_id = ? AND draft_id IS NULL AND number > ?',
          file.id,
          base.number,
        ),
      };
    }
    res.json({
      cr,
      file,
      workspace,
      draft,
      base: versionView(base),
      head: versionView(head),
      main: versionView(main),
      mergedVersion: cr.merge_version_id ? versionView(wf.version(cr.merge_version_id)) : null,
      writerPlan: isOpen ? await wf.plannedWriter(cr.id) : null,
      interactions: isOpen && file.kind === 'xlsx' ? await wf.interactions(cr.id) : null,
      mergeRecord: mergeRecord(wf, cr.id),
      reviewers,
      approvals,
      required,
      blockers,
      rule,
      impact,
      checks: wf.latestChecks(cr.id, head.id),
      requireChecks: !!workspace.require_checks,
      timeline,
      versions,
      summary: diff.summary,
      counts: diff.counts,
      merge,
      threads: await threads(wf, cr.id, file.kind, head.id),
      users: usersById(wf),
    });
  });

  // the Changes view: the diff between two versions of the draft (default: start -> head)
  r.get('/change-requests/:id/diff', async (req, res) => {
    const cr = wf.cr(id(req.params.id));
    const draft = wf.draft(cr.draft_id);
    const file = wf.file(cr.file_id);
    const fromId = req.query.from ? id(req.query.from, 'version') : draft.base_version_id;
    const toId = req.query.to ? id(req.query.to, 'version') : draft.head_version_id;
    const diff = await wf.compareVersions(fromId, toId);
    const from = wf.version(fromId);
    const to = wf.version(toId);
    const [before, after] = await Promise.all([
      wf.model(file.kind, from.blob),
      wf.model(file.kind, to.blob),
    ]);
    // key outputs in both versions, so the cell details can say which outputs an edited cell feeds
    let outputs = null;
    if ('sheets' in before && 'sheets' in after) {
      const [inBefore, inAfter] = await Promise.all([
        wf.outputPositions(file.id, before),
        wf.outputPositions(file.id, after),
      ]);
      outputs = inAfter.map((o, i) => ({
        id: o.id,
        label: o.label,
        after: o.pos,
        before: inBefore[i]?.pos ?? null,
      }));
    }
    res.json({
      kind: file.kind,
      diff,
      from: versionView(from),
      to: versionView(to),
      before,
      after,
      outputs,
      threads: await threads(wf, cr.id, file.kind, draft.head_version_id),
      users: usersById(wf),
    });
  });

  // a standard Word redline (tracked changes) of a document change request
  r.get('/change-requests/:id/redline', async (req, res) => {
    const cr = wf.cr(id(req.params.id));
    const file = wf.file(cr.file_id);
    if (file.kind !== 'docx') throw new HttpError(400, 'Redlines are for documents.');
    const draft = wf.draft(cr.draft_id);
    const base = wf.version(draft.base_version_id);
    const head = wf.version(draft.head_version_id);
    const redline = await redlineDocx(
      await wf.storage.get(base.blob),
      await wf.storage.get(head.blob),
      wf.user(cr.author_id).name,
      new Date(head.created_at),
    );
    const name = `${file.name.replace(/\.docx$/i, '')} - redline #${cr.number}.docx`;
    sendDownload(res, redline, name, engineFor('docx').mime);
  });

  r.get('/change-requests/:id/evidence', async (req, res) => {
    const evidence = await buildEvidence(wf, id(req.params.id), actorOf(db, req));
    if (!req.query.download) {
      res.json(evidence);
      return;
    }
    const { number, title } = evidence.changeRequest;
    const name = `Evidence - change request ${number} - ${title}`.slice(0, EVIDENCE_NAME_LENGTH);
    sendDownload(
      res,
      Buffer.from(JSON.stringify(evidence, null, 2)),
      `${name}.json`,
      'application/json',
    );
  });

  r.post('/change-requests/:id/comments', (req, res) => {
    const body = bodyOf(req);
    const comment = wf.addComment(
      id(req.params.id),
      text(body, 'body'),
      anchor(body, 'anchor'),
      body.parentId ? id(body.parentId, 'thread') : null,
      actorOf(db, req),
    );
    res.json(comment);
  });

  r.post('/comments/:id/resolve', (req, res) => {
    // resolving is the default; { resolved: false } reopens the thread
    const reopen = bodyOf(req).resolved === false;
    wf.resolveComment(id(req.params.id), !reopen, actorOf(db, req));
    res.json({ ok: true });
  });

  r.post('/change-requests/:id/reviews', (req, res) => {
    const body = bodyOf(req);
    const state = body.state === 'changes_requested' ? 'changes_requested' : 'approved';
    wf.review(id(req.params.id), state, text(body, 'body'), actorOf(db, req));
    res.json({ ok: true });
  });

  r.put('/change-requests/:id/reviewers', (req, res) => {
    wf.setReviewers(id(req.params.id), textList(bodyOf(req), 'reviewers'), actorOf(db, req));
    res.json({ ok: true });
  });

  r.post('/change-requests/:id/rerun-checks', async (req, res) => {
    await wf.runChecks(id(req.params.id));
    res.json({ ok: true });
  });

  // what merging with these conflict decisions would do, without merging
  r.post('/change-requests/:id/merge-preview', async (req, res) => {
    const crId = id(req.params.id);
    const decisions = resolutions(bodyOf(req));
    const plan = await wf.computeMerge(crId, decisions);
    const isWorkbook = wf.file(wf.cr(crId).file_id).kind === 'xlsx';
    res.json({
      mainMoved: plan.mainMoved,
      conflicts: plan.conflicts,
      unresolved: plan.unresolved.length,
      stats: plan.stats,
      impact: await wf.crImpact(crId, decisions),
      writer: plan.unresolved.length === 0 ? await wf.plannedWriter(crId, decisions) : null,
      interactions: isWorkbook ? await wf.interactions(crId, decisions) : null,
      ...(await wf.allBlockers(crId, decisions)),
    });
  });

  r.post('/change-requests/:id/merge', async (req, res) => {
    const version = await wf.merge(id(req.params.id), resolutions(bodyOf(req)), actorOf(db, req));
    res.json(versionView(version));
  });

  r.post('/change-requests/:id/close', (req, res) => {
    wf.closeChangeRequest(id(req.params.id), actorOf(db, req));
    res.json({ ok: true });
  });

  r.post('/change-requests/:id/reopen', (req, res) => {
    wf.closeChangeRequest(id(req.params.id), actorOf(db, req), true);
    res.json({ ok: true });
  });
}
