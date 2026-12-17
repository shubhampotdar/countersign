/**
 * Routes for change requests: the page, the Changes view, the Word redline,
 * the evidence pack, comments, reviews, reviewers, checks, the merge preview
 * and the merge itself, closing and reopening.
 */
import { combinesWords } from '../workflow/merge-plan';
import type { VersionRow } from '../db/tables/versions';
import * as api from '../../shared/api/change-requests';
import { modelRef } from '../work/model-ref';
import type { ModelRef } from '../work/tasks/context';
import type { MergeConflict } from '../../engine';
import * as evidenceApi from '../../shared/api/evidence';
import type { ChangeRequestRow } from '../db/tables/change-requests';
import { buildEvidence, evidenceList } from '../evidence';
import { RateLimit } from '../auth/rate-limit';
import type { AuditEntry } from '../auth/audit';
import { HttpError } from '../errors';
import { FILE_KINDS } from '../file-kinds';
import type { Logger } from '../log';
import { stem } from '../text';
import type { Workflow } from '../workflow';
import { inTime as within, STILL_RUNNING } from '../workflow/in-time';
import {
  attempt,
  CHANGES_NOT_CHECKED,
  MERGE_NOT_CHECKED,
  valueOr,
} from '../workflow/read-refusals';
import { FileReply, OK, RawJson, type Route, route } from './route';
import { selfCheckOf, storedNotCarried } from '../not-carried';
import { CONFLICTS_PAGE, GONE_SHOWN, UNPLACED_SHOWN } from '../../shared/api/bounds';
import { clipDeep, clipText, shownCombined, shownConflict, unmarked } from '../bounds';
import { decidedConflictOf } from '../evidence';
import {
  commentView,
  draftVersionsOf,
  eventView,
  repliesOf,
  threads,
  withUsers,
  versionView,
} from './views';
import { accessTo, changeRequestAt, commentAt, inWorkspace } from './access';
import {
  EMBEDDED_PAGE_SIZE,
  FIRST_ASCENDING,
  FIRST_DESCENDING,
  keyFrom,
  mapPage,
  pageOf,
} from './pages';

/** A conflict, as the merged-file diff looks for it. */
const conflictAt = (c: MergeConflict) => ({
  id: c.id,
  kind: c.kind,
  sheet: c.sheet,
  location: c.location,
});

/** Long titles are cut so the evidence file name stays usable. */
const EVIDENCE_NAME_LENGTH = 120;

/** Everyone whose review the page lists, with the state of their latest review. */
function reviewerRows(
  wf: Workflow,
  cr: ChangeRequestRow,
  rule: api.ImpactRule | null,
): api.ReviewerState[] {
  const latest = wf.approvalsOf(cr.id);
  const headVersionId = wf.draft(cr.draftId).headVersionId;
  const ids = new Set(wf.db.reviewers.of(cr.id));
  for (const userId of latest.keys()) ids.add(userId);
  const ruleNeedsApprover = !!rule?.applies && rule.triggered.length > 0;
  if (rule && ruleNeedsApprover) ids.add(rule.approver);
  return [...ids].map((userId) => {
    const approval = latest.get(userId);
    const review = approval?.review;
    const stale =
      !!review &&
      review.state === 'approved' &&
      !review.dismissed &&
      review.versionId !== headVersionId;
    let state: api.ReviewerState['state'] = 'pending';
    if (review) state = review.dismissed ? 'dismissed' : review.state;
    return {
      userId,
      state,
      at: review?.createdAt ?? null,
      body: review?.body ?? '',
      requiredByRule: ruleNeedsApprover && rule?.approver === userId,
      versionNumber: review ? wf.version(review.versionId).number : null,
      versionSha: review?.versionSha ?? null,
      stale,
      dismissedReason: review?.dismissedReason ?? null,
      counts: approval?.counts ?? true,
      notCountedReason: approval?.reason ?? null,
    };
  });
}

/** The latest merge attempt, with its JSON columns parsed. */
export function mergeRecordOf(wf: Workflow, crId: number): api.MergeRecord | null {
  const record = wf.db.merges.latest(crId);
  if (!record) return null;
  return {
    id: record.id,
    createdAt: record.createdAt,
    mergedBy: record.mergedBy,
    writer: record.writer,
    notices: JSON.parse(record.notices ?? '[]'),
    selfCheck: selfCheckOf(record.selfCheck),
    lost: JSON.parse(record.lost ?? '[]'),
    notRecalculated: JSON.parse(record.notRecalculated ?? '[]'),
    // absent from a merge recorded before it was kept: not known, never none
    ...storedNotCarried(record.notCarried),
    mergeChecks: JSON.parse(record.mergeChecks ?? '[]'),
  };
}

export function changeRequestRoutes(wf: Workflow, log: Logger): Route[] {
  // one per server, as the routes are
  const comments = new RateLimit(
    api.COMMENTS_PER_PERSON.max,
    api.COMMENTS_PER_PERSON.minutes * 60_000,
    'Too many comments',
  );
  const reviews = new RateLimit(
    api.REVIEWS_PER_PERSON.max,
    api.REVIEWS_PER_PERSON.minutes * 60_000,
    'Too many reviews',
  );
  // what one person may read in a while (single conflicts, evidence packs and their pages,
  // merged-file diffs) is limited where the other limits are, for each visitor in the demo
  // (api/index.ts, after the access check)
  const { db } = wf;
  /** the merged file's work, if it is in by the page's deadline; null while it is still running */
  const inTime = async <T>(work: Promise<T>, until: number): Promise<T | null> => {
    const result = await within(work, until, log, 'Writing the merged file');
    return result === STILL_RUNNING ? null : result;
  };

  /** A page of a change request's timeline, newest first. */
  const timelineOf = (crId: number, below: number, limit: number) =>
    mapPage(
      pageOf(db.events.pageOfChangeRequestBefore(crId, below, limit + 1), limit, (e) => e.id),
      eventView,
    );

  return [
    route(
      api.listTimeline,
      inWorkspace('read', changeRequestAt()),
      async ({ params, query, found }) =>
        withUsers(
          wf,
          found[0].workspace.id,
          await timelineOf(params.id, keyFrom(query.cursor, FIRST_DESCENDING), query.limit),
        ),
    ),

    route(api.listThreads, inWorkspace('read', changeRequestAt()), async ({ params, query }) => {
      const cr = wf.cr(params.id);
      const draft = wf.draft(cr.draftId);
      return withUsers(
        wf,
        cr.workspaceId,
        await threads(
          wf,
          log,
          cr.id,
          wf.file(cr.fileId).kind,
          draft.headVersionId,
          keyFrom(query.cursor, FIRST_DESCENDING),
          query.limit,
        ),
      );
    }),

    route(api.listReplies, inWorkspace('read', commentAt()), async ({ params, query, found }) =>
      withUsers(
        wf,
        found[0].workspace.id,
        await repliesOf(wf, params.id, keyFrom(query.cursor, FIRST_ASCENDING), query.limit),
      ),
    ),

    route(
      api.getChangeRequest,
      inWorkspace('read', changeRequestAt()),
      async ({ params, who, found }) => {
        // the merged file is waited for until then; past it, the page says it is being checked
        const until = Date.now() + wf.answerWithinMs;
        const cr = wf.cr(params.id);
        const draft = wf.draft(cr.draftId);
        const file = wf.file(cr.fileId);
        const workspace = wf.workspace(cr.workspaceId);
        const isOpen = cr.status === 'open';
        const head = wf.version(draft.headVersionId);
        const base = wf.version(draft.baseVersionId);
        const main = wf.version(file.mainVersionId);
        // a read never fails because an act would be refused: what the engine cannot do for
        // this request (a merge over its budget, a file over a lowered limit, work that
        // stopped) is said where that work would show, and the rest of the page answers
        const planned =
          cr.status === 'merged'
            ? null
            : await attempt(log, 'Working out the merge', MERGE_NOT_CHECKED, () =>
                wf.computeMerge(cr.id),
              );
        const plan = planned?.ok ? planned.value : null;
        const refused = planned && !planned.ok ? planned.refusal : undefined;
        // everything below that needs the merge has this one: never a merge of its own, onto a
        // Main that may have moved since
        const onPlan = plan ?? undefined;
        const ruleNow = isOpen
          ? valueOr(
              await attempt(log, 'Judging the impact rule', MERGE_NOT_CHECKED, () =>
                wf.impactRule(cr.id, {}, refused, onPlan),
              ),
              null,
            )
          : null;
        const reviewers = reviewerRows(wf, cr, ruleNow);
        const impact = valueOr(
          await attempt(log, 'Working out the impact', MERGE_NOT_CHECKED, () =>
            wf.crImpact(cr.id, {}, refused, onPlan),
          ),
          null,
        );
        const timeline = await timelineOf(cr.id, FIRST_DESCENDING, EMBEDDED_PAGE_SIZE);
        const compared = await attempt(log, 'Comparing the draft', CHANGES_NOT_CHECKED, () =>
          wf.compareVersions(base.id, head.id),
        );
        let merge = { mainMoved: main.id !== base.id, conflicts: 0, mainVersionsSince: 0 };
        if (isOpen)
          merge = {
            mainMoved: plan?.mainMoved ?? merge.mainMoved,
            conflicts: plan?.conflicts.length ?? 0,
            mainVersionsSince: db.versions.countMainAfter(file.id, base.number),
          };
        const interactions =
          isOpen && plan && file.kind === 'xlsx'
            ? valueOr(
                await attempt(log, 'Finding interactions', MERGE_NOT_CHECKED, () =>
                  wf.interactionsOf(cr.id, plan),
                ),
                null,
              )
            : null;
        // last: the merged file, the slowest, is waited for only until the deadline, and a
        // worker still busy with it after the answer holds up nothing this page needed
        const blocking = await attempt(
          log,
          'Finding what blocks the merge',
          MERGE_NOT_CHECKED,
          () => wf.allBlockers(cr.id, {}, until, refused, onPlan),
        );
        // the merge cannot be offered: said first among what blocks it, and beside the action
        const mergeRefusal = isOpen ? (refused ?? (blocking.ok ? null : blocking.refusal)) : null;
        const { blockers, approvals, required, rule, checkingMergedFile } = blocking.ok
          ? blocking.value
          : {
              ...wf.mergeBlockers(cr.id),
              rule: null,
              checkingMergedFile: false,
            };
        if (mergeRefusal && blockers[0] !== mergeRefusal.message)
          blockers.unshift(mergeRefusal.message);
        // from the check the blockers waited for, as the merge page has it, for the merge this page
        // worked out: never a new merge (Main may have moved meanwhile). Left off while unknown
        const notCarried = isOpen && plan && !mergeRefusal ? wf.knownNotCarried(plan) : null;
        const access = accessTo(who(), found[0]);
        // closed, and allowed to reopen it by role: whether it can be, now
        const reopening =
          cr.status === 'closed' && access.actions.includes('contribute')
            ? wf.reopenRefusal(cr.id)
            : null;
        const other = cr.status === 'open' ? undefined : db.changeRequests.openOfDraft(draft.id);
        return withUsers(wf, cr.workspaceId, {
          access: reopening
            ? { ...access, refusals: { ...access.refusals, reopen: reopening.message } }
            : access,
          cr,
          openRequestId: other?.id ?? null,
          file,
          workspace,
          draft,
          base: versionView(base),
          head: versionView(head),
          main: versionView(main),
          mergedVersion: cr.mergeVersionId ? versionView(wf.version(cr.mergeVersionId)) : null,
          writerPlan:
            isOpen && plan && !mergeRefusal
              ? valueOr(
                  await attempt(log, 'Planning the writer', MERGE_NOT_CHECKED, () =>
                    // of the merge this page worked out, never one onto a Main that moved since
                    inTime(wf.writerOf(plan), until),
                  ),
                  null,
                )
              : null,
          // the engine names at most a dozen pairs; their labels are a cell's text, clipped
          interactions: interactions && clipDeep(interactions, unmarked),
          mergeRecord: mergeRecordOf(wf, cr.id),
          reviewers,
          askedReviewers: wf.db.reviewers.of(cr.id),
          approvals,
          required,
          blockers: blockers.map(clipText),
          checkingMergedFile,
          ...notCarried,
          mergeRefusal,
          rule,
          impact,
          checks: wf.latestChecks(cr.id, head.id),
          requireChecks: workspace.requireChecks,
          expectedChecks: wf.expectedChecks(cr.id),
          // the newest page, shown oldest first
          timeline: timeline.items.toReversed(),
          timelineNextCursor: timeline.nextCursor,
          // the newest page, shown oldest first; older ones from GET /drafts/:id/versions
          ...(({ items, nextCursor }) => ({
            versions: items.toReversed(),
            versionsNextCursor: nextCursor,
          }))(draftVersionsOf(wf, draft.id, FIRST_DESCENDING, EMBEDDED_PAGE_SIZE)),
          summary: compared.ok ? compared.value.summary : compared.refusal.message,
          counts: compared.ok ? compared.value.counts : null,
          changesRefusal: compared.ok ? null : compared.refusal,
          merge,
          ...(({ items, nextCursor }) => ({
            threads: items.toReversed(),
            threadsNextCursor: nextCursor,
          }))(await threads(wf, log, cr.id, file.kind, head.id)),
          totals: {
            ...(({ threads: t, resolved }) => ({ threads: t, resolvedThreads: resolved }))(
              db.comments.threadCounts(cr.id),
            ),
            versions: db.versions.countInDraft(draft.id),
            timeline: db.events.countOfChangeRequest(cr.id),
          },
        });
      },
    ),

    // the Changes view: the diff between two versions of the draft (default: start -> head)
    route(
      api.getChangeRequestDiff,
      inWorkspace('read', changeRequestAt()),
      async ({ params, query }) => {
        const cr = wf.cr(params.id);
        const draft = wf.draft(cr.draftId);
        const file = wf.file(cr.fileId);
        const from = wf.records.versionOf(file.id, query.from ?? draft.baseVersionId);
        const to = wf.records.versionOf(file.id, query.to ?? draft.headVersionId);
        const extra = withUsers(wf, cr.workspaceId, {
          from: versionView(from),
          to: versionView(to),
          ...(({ items, nextCursor }) => ({
            threads: items.toReversed(),
            threadsNextCursor: nextCursor,
          }))(await threads(wf, log, cr.id, file.kind, draft.headVersionId)),
        });
        const worked = await attempt(
          log,
          'Comparing for the Changes view',
          CHANGES_NOT_CHECKED,
          () =>
            Promise.all([
              // a workbook is drawn a window at a time (sheet-window): no whole model is sent
              file.kind === 'docx' ? wf.modelJson(file.kind, modelRef(from)) : null,
              file.kind === 'docx' ? wf.modelJson(file.kind, modelRef(to)) : null,
              wf.compareVersions(from.id, to.id),
            ]),
        );
        // what stopped the comparison, in place of it: the threads are as ever
        if (!worked.ok)
          return {
            kind: 'refused' as const,
            fileKind: file.kind,
            refusal: worked.refusal,
            ...extra,
            outputs: null,
          };
        const [before, after, compared] = worked.value;
        const diff = new RawJson(compared.json);
        if (before && after)
          return {
            kind: 'docx' as const,
            diff,
            before: new RawJson(before),
            after: new RawJson(after),
            outputs: null,
            ...extra,
          };
        // key outputs in both versions, so the cell details can say which outputs an edited cell feeds
        const placed = await attempt(log, 'Placing the key outputs', CHANGES_NOT_CHECKED, () =>
          Promise.all([
            wf.outputPositions(file.id, { blob: modelRef(from) }),
            wf.outputPositions(file.id, { blob: modelRef(to) }),
          ]),
        );
        // the diff shows without them: they only say which outputs an edited cell feeds
        const [inBefore, inAfter] = placed.ok ? placed.value : [[], []];
        const outputs = inAfter.map((o, i) => ({
          id: o.id,
          label: o.label,
          after: o.pos,
          before: inBefore[i]?.pos ?? null,
        }));
        return { kind: 'xlsx' as const, diff, outputs, ...extra };
      },
    ),

    // a standard Word redline (tracked changes) of a document change request
    route(api.downloadRedline, inWorkspace('read', changeRequestAt()), async ({ params }) => {
      const cr = wf.cr(params.id);
      const file = wf.file(cr.fileId);
      if (file.kind !== 'docx')
        throw new HttpError('invalid_request', 'Redlines are for documents.');
      const draft = wf.draft(cr.draftId);
      const base = wf.version(draft.baseVersionId);
      const head = wf.version(draft.headVersionId);
      const redline = await wf.engine.run('redline', {
        base: base.blob,
        head: head.blob,
        author: wf.user(cr.authorId).name,
        date: head.createdAt,
      });
      return new FileReply(
        Buffer.from(redline.buffer, redline.byteOffset, redline.byteLength),
        `${stem(file.name)} - redline #${cr.number}.docx`,
        FILE_KINDS.docx.mime.docx,
      );
    }),

    route(
      evidenceApi.getEvidence,
      inWorkspace('read', changeRequestAt()),
      async ({ params, query, actor, attachment }) => {
        const evidence = await buildEvidence(wf, params.id, actor());
        if (query.download) {
          const { number, title } = evidence.changeRequest;
          const name = `Evidence - change request ${number} - ${title}`;
          attachment(`${name.slice(0, EVIDENCE_NAME_LENGTH)}.json`);
        }
        return evidence;
      },
    ),

    route(
      evidenceApi.getEvidenceList,
      inWorkspace('read', changeRequestAt()),
      // the rest of a list the pack cut: worked out as the pack is, a page at a time
      async ({ params, query, actor }) => {
        return evidenceList(wf, params.id, actor(), query.section, query.from);
      },
    ),

    route(
      api.addComment,
      inWorkspace('comment', changeRequestAt()),
      async ({ params, body, actor, onCommit, committed }) => {
        comments.take(actor());
        onCommit(commentView);
        await wf.addComment(
          params.id,
          body.body,
          body.anchor ?? null,
          body.parentId ?? null,
          actor(),
        );
        return committed();
      },
      { writes: 'settles' },
    ),

    // resolving is the default; { resolved: false } reopens the thread
    route(api.resolveComment, inWorkspace('comment', commentAt()), ({ params, body, actor }) => {
      wf.resolveComment(params.id, body.resolved, actor());
      return OK;
    }),

    route(api.review, inWorkspace('review', changeRequestAt()), ({ params, body, actor }) => {
      reviews.take(actor());
      wf.review(params.id, body.state, body.body, actor(), body.versionId);
      return OK;
    }),

    route(
      api.setReviewers,
      inWorkspace('contribute', changeRequestAt()),
      ({ params, body, actor }) => {
        wf.setReviewers(params.id, body.reviewers, actor(), body.shownReviewers);
        return OK;
      },
    ),

    route(
      api.rerunChecks,
      inWorkspace('contribute', changeRequestAt()),
      async ({ params, onCommit, committed }) => {
        onCommit(() => OK);
        await wf.rerunChecks(params.id);
        return committed();
      },
      { writes: 'settles' },
    ),

    // what merging with these conflict decisions would do, without merging
    // stores nothing: what a merge would do is worked out, and kept only in memory
    route(
      api.previewMerge,
      inWorkspace('merge', changeRequestAt()),
      async ({ params, body }) => {
        const until = Date.now() + wf.answerWithinMs;
        const crId = params.id;
        const chosen = body.resolutions;
        const plan = await wf.computeMerge(crId, chosen);
        const kind = wf.file(wf.cr(crId).fileId).kind;
        const isWorkbook = kind === 'xlsx';
        // everything below is of this one merge: never worked out again, onto a Main that moved since
        const impact = await wf.crImpact(crId, chosen, undefined, plan);
        const interactions = isWorkbook ? await wf.interactionsOf(crId, plan) : null;
        // last: the merged file, waited for only until the deadline
        const { blockers, approvals, required, rule, checkingMergedFile } = await wf.allBlockers(
          crId,
          chosen,
          until,
          undefined,
          plan,
        );
        const checkedAtMerge = (await inTime(wf.mergeChecks(crId, chosen, plan), until)) ?? [];
        // decisions sent or held for a conflict this merge no longer has
        const present = new Set(plan.conflicts.map((c) => c.id));
        const gone = [...new Set([...Object.keys(chosen), ...body.held])].filter(
          (id) => !present.has(id),
        );
        // from the check the blockers waited for; null when it has not finished (the blockers say why)
        const notCarried = wf.knownNotCarried(plan);
        const carried = notCarried ?? { notCarried: null };
        return {
          mainVersionId: plan.main.id,
          draftVersionId: plan.head.id,
          decisions: api.decisionsToken(chosen),
          // the merged file is checked for these decisions only once every conflict is decided
          ready: plan.unresolved.length === 0 && blockers.length === 0 && !checkingMergedFile,
          mainMoved: plan.mainMoved,
          combineWords: combinesWords(plan, kind),
          ...shownCombined(plan.combined),
          // a page of them, clipped: every decision still counts, in `decisions` and `decided`
          conflicts: plan.conflicts
            .slice(body.conflictsFrom, body.conflictsFrom + CONFLICTS_PAGE)
            .map(shownConflict),
          conflictsFrom: body.conflictsFrom,
          conflictCount: plan.conflicts.length,
          decided: plan.conflicts.length - plan.unresolved.length,
          unresolved: plan.unresolved.length,
          gone: gone.slice(0, GONE_SHOWN),
          goneCount: gone.length,
          stats: plan.stats,
          impact,
          writer: plan.unresolved.length === 0 ? await inTime(wf.writerOf(plan), until) : null,
          // the engine names at most a dozen pairs; their labels are a cell's text, clipped
          interactions: interactions && clipDeep(interactions, unmarked),
          blockers: blockers.map(clipText),
          approvals,
          required,
          rule,
          checkingMergedFile,
          ...carried,
          ...(plan.notices.length ? { notices: plan.notices.map(clipText) } : {}),
          ...(checkedAtMerge.length ? { mergeChecks: checkedAtMerge } : {}),
        };
      },
      { writes: 'nothing' },
    ),

    // the merged file as a diff, before merging: a workbook a sheet at a time
    route(
      api.getMergedDiff,
      inWorkspace('merge', changeRequestAt()),
      async ({ params, body }) => {
        const crId = params.id;
        const chosen = body.resolutions;
        // refuses a decision a conflict does not offer, as the preview does
        const plan = await wf.computeMerge(crId, chosen);
        const file = wf.file(wf.cr(crId).fileId);
        const side = body.against === 'main' ? plan.main : plan.head;
        // Main not moved: merging is a copy of the draft
        const after: ModelRef = plan.key ? { merge: plan.key } : { blob: modelRef(plan.head) };
        const extra = {
          mainVersionId: plan.main.id,
          draftVersionId: plan.head.id,
          against: body.against,
          decisions: api.decisionsToken(chosen),
          unresolved: plan.unresolved.length,
        };
        const decided = plan.conflicts.filter((c) => c.resolution !== undefined).map(conflictAt);
        // an undecided conflict is shown where a decision other than Main's would write
        const undecided = plan.unresolved.map((c) => ({
          ...conflictAt(c),
          tryWith: c.options.find((o) => o.key !== 'main')?.key ?? null,
        }));
        const worked = await attempt(log, 'Comparing the merged file', CHANGES_NOT_CHECKED, () =>
          wf.engine.run('mergedDiff', {
            kind: file.kind,
            against: modelRef(side),
            after,
            ...(body.sheet === undefined ? {} : { sheet: body.sheet }),
            decided,
            undecided,
          }),
        );
        if (!worked.ok)
          return {
            kind: 'refused' as const,
            fileKind: file.kind,
            refusal: worked.refusal,
            ...extra,
            sheets: [],
            sheet: null,
            decided: [],
            undecided: [],
            unplaced: [],
            unplacedCount: 0,
            outputs: null,
            notRecalculated: [],
          };
        const parts = worked.value;
        if (parts.noSuchSheet)
          throw new HttpError('not_found', 'This comparison has no sheet of that name.');
        const shown = {
          ...extra,
          diff: new RawJson(parts.diff),
          before: new RawJson(parts.before),
          after: new RawJson(parts.after),
          sheets: parts.sheets,
          sheet: parts.sheet,
          decided: parts.decided,
          undecided: parts.undecided,
          unplaced: parts.unplaced.slice(0, UNPLACED_SHOWN),
          unplacedCount: parts.unplaced.length,
          notRecalculated: parts.notRecalculated,
        };
        if (file.kind === 'docx')
          return {
            kind: 'docx' as const,
            ...shown,
            // the paragraphs the merge combined, where they are in the merged file
            ...(plan.combined?.length ? { combined: plan.combined.map((c) => c.block) } : {}),
            outputs: null,
          };
        // the key outputs on the sheet shown; the diff shows without them
        const placed = await attempt(log, 'Placing the key outputs', CHANGES_NOT_CHECKED, () =>
          Promise.all([
            wf.outputPositions(file.id, { blob: modelRef(side) }),
            wf.outputPositions(file.id, after),
          ]),
        );
        const [inBefore, inAfter] = placed.ok ? placed.value : [[], []];
        const outputs = inAfter
          .map((o, i) => ({
            id: o.id,
            label: o.label,
            after: o.pos,
            before: inBefore[i]?.pos ?? null,
          }))
          .filter(
            (o) =>
              (o.after !== null && o.after.sheet === parts.sheet) ||
              (o.before !== null && o.before.sheet === parts.beforeSheet),
          );
        return { kind: 'xlsx' as const, ...shown, outputs };
      },
      { writes: 'nothing' },
    ),

    // one conflict whole, where answers clip it: as Main and the draft stand, or as the merge kept it
    route(
      api.getConflict,
      inWorkspace('read', changeRequestAt()),
      async ({ params }) => {
        const cr = wf.cr(params.id);
        if (cr.status === 'merged') {
          // the one decision, by its id: never the whole list the merge kept
          const decision = decidedConflictOf(wf, cr.id, params.conflictId);
          if (!decision) throw noSuchConflict();
          return { state: 'merged' as const, decision };
        }
        // the plan the page and the preview work from (no decisions), never one of its own
        const plan = await wf.computeMerge(cr.id);
        const conflict = plan.conflicts.find((c) => c.id === params.conflictId);
        if (!conflict) throw noSuchConflict();
        return {
          state: 'open' as const,
          mainVersionId: plan.main.id,
          draftVersionId: plan.head.id,
          conflict,
        };
      },
      { writes: 'nothing' },
    ),

    route(
      api.merge,
      inWorkspace('merge', changeRequestAt()),
      async (ctx) => {
        // the merge, its place on the audit log and its answer commit together
        ctx.onCommit((merged: VersionRow) => {
          const cr = wf.cr(ctx.params.id);
          ctx.audit({
            action: 'merged',
            target: { type: 'change-request', id: cr.id, label: `#${cr.number} ${cr.title}` },
            workspaceId: cr.workspaceId,
            detail: { file: cr.fileId, version: merged.number, author: cr.authorId },
          });
          return versionView(merged);
        });
        try {
          await wf.merge(ctx.params.id, ctx.body.resolutions, ctx.actor(), {
            mainVersionId: ctx.body.mainVersionId,
            draftVersionId: ctx.body.draftVersionId,
            combineWords: ctx.body.combineWords,
          });
        } catch (error) {
          // whatever the merge refuses with, after someone asked for it, is on the record
          if (error instanceof HttpError) auditRefusal(wf, ctx, error);
          throw error;
        }
        return ctx.committed();
      },
      // refused by who may merge, before any of the above: on the record too
      {
        refused: (refusal, error) => auditRefusal(wf, refusal, error),
      },
    ),

    route(
      api.closeChangeRequest,
      inWorkspace('contribute', changeRequestAt()),
      ({ params, actor }) => {
        wf.closeChangeRequest(params.id, actor());
        return OK;
      },
    ),

    route(
      api.reopenChangeRequest,
      inWorkspace('contribute', changeRequestAt()),
      ({ params, actor }) => {
        wf.closeChangeRequest(params.id, actor(), true);
        return OK;
      },
    ),
  ];
}

/**
 * The audit entry for a merge refused after someone asked for it: its reason
 * code, the kinds of what stopped it, and how many. Never the sentences: they
 * carry figures and words from the file, and the audit log is read by
 * administrators who may not be members of the workspace. The timeline,
 * which only members see, keeps the words.
 */
function auditRefusal(
  wf: Workflow,
  ctx: { params: unknown; audit: (entry: AuditEntry) => void },
  error: HttpError,
): void {
  const { id } = (ctx.params ?? {}) as { id?: number };
  const cr = id === undefined ? undefined : wf.db.changeRequests.get(id);
  if (!cr) return;
  const listed = error.extra.blockers ?? error.extra.residue;
  ctx.audit({
    action: 'merge-refused',
    target: { type: 'change-request', id: cr.id, label: `#${cr.number} ${cr.title}` },
    workspaceId: cr.workspaceId,
    detail: {
      reason: typeof error.extra.reason === 'string' ? error.extra.reason : error.code,
      kinds: error.kinds.length ? error.kinds.join(', ') : null,
      problems: Array.isArray(listed) ? listed.length : 1,
    },
  });
}

function noSuchConflict(): HttpError {
  return new HttpError(
    'not_found',
    'This change request has no such conflict now. Main or the draft may have moved: ask for the merge preview again.',
  );
}
