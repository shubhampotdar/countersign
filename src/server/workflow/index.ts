/**
 * The workflow layer: workspaces, files, drafts (branches), versions
 * (commits), change requests (pull requests), reviews, comments, checks and
 * merging. File-type specifics live behind `FileEngine` (src/engine).
 *
 * `Workflow` is the one object the API routes, the seed scripts and the
 * tests use. It holds the shared core (database, blob store, caches) and
 * exposes the operations, which live one concern per file in this folder as
 * plain functions of that core.
 */
import { ANSWER_WITHIN_MS } from './merge-rules';
import type { FileKind, Pos } from '../../engine';
import type { BlobStore } from '../blobs/blob-store';
import type { Db } from '../db';
import type { ChangeRequestRow } from '../db/tables/change-requests';
import type { DraftRow } from '../db/tables/drafts';
import type { FileRow } from '../db/tables/files';
import type { UserRow } from '../db/tables/users';
import type { VersionRow } from '../db/tables/versions';
import type { WorkspaceRow } from '../db/tables/workspaces';
import { errorFields, type Logger } from '../log';
import type { EngineWork } from '../work/engine-work';
import type { CellTextPart, SheetWindowPart } from '../work/tasks/files';
import type { FindPart, TracePart } from '../work/tasks/comparing';
import * as changeRequests from './change-requests';
import * as approvals from './approvals';
import * as checks from './checks';
import * as comparisons from './comparisons';
import type { RowKey } from '../../shared/api/files';
import * as copies from './copies';
import type { WorkflowCore } from './core';
import * as drafts from './drafts';
import * as rebasing from './rebase';
import * as files from './files';
import * as history from './history';
import * as keyOutputs from './key-outputs';
import * as merging from './merge';
import * as mergePlan from './merge-plan';
import * as mergeRules from './merge-rules';
import { Records } from './records';
import { Results } from './results';

export type { MergePlan } from './merge-plan';

/** Yield to the event loop between change requests, so warming up never delays a request. */
const nextTick = (): Promise<void> => new Promise((resolve) => setImmediate(resolve));

/** Results of engine work kept when no size is given (COUNTERSIGN_CACHE_MB). */
const DEFAULT_CACHE_BYTES = 256 * 1024 * 1024;

export class Workflow {
  readonly records: Records;
  readonly results: Results;
  private readonly core: WorkflowCore;

  /**
   * How long a page waits for the merged file to be written and checked,
   * from when it was asked for; past it the page says the check is running.
   */
  answerWithinMs = ANSWER_WITHIN_MS;

  constructor(
    readonly db: Db,
    readonly blobs: BlobStore,
    readonly log: Logger,
    readonly engine: EngineWork,
    cacheBytes = DEFAULT_CACHE_BYTES,
  ) {
    this.records = new Records(db);
    this.results = new Results(engine, cacheBytes);
    this.core = { db, blobs, log, records: this.records, engine, results: this.results };
  }

  /** Bind an operation to this workflow's core, keeping its parameter names and types. */
  private op<A extends unknown[], R>(fn: (core: WorkflowCore, ...args: A) => R) {
    return (...args: A): R => fn(this.core, ...args);
  }

  // records
  readonly user = (id: string): UserRow => this.records.user(id);
  readonly workspace = (id: number): WorkspaceRow => this.records.workspace(id);
  readonly file = (id: number): FileRow => this.records.file(id);
  readonly draft = (id: number): DraftRow => this.records.draft(id);
  readonly version = (id: number): VersionRow => this.records.version(id);
  readonly cr = (id: number): ChangeRequestRow => this.records.cr(id);
  readonly versionLabel = (v: VersionRow): string => this.records.versionLabel(v);
  readonly event = (...args: Parameters<Records['event']>): void => this.records.event(...args);

  /** The parsed model of a stored file, as JSON for the browser (cached). */
  modelJson(kind: FileKind, blob: string): Promise<Uint8Array> {
    return this.results.of('modelJson', { kind, blob });
  }

  /**
   * Some rows and columns of one sheet of a stored workbook: kept, shared while it is worked out,
   * and a failure remembered, as every read the engine works out (a grid asks for the same
   * windows again as it scrolls back)
   */
  sheetWindow(
    kind: FileKind,
    blob: string,
    at: { sheet?: string; row: number; rows: number; col: number; cols: number },
  ): Promise<SheetWindowPart> {
    return this.results.of('sheetWindow', { kind, blob, ...at });
  }

  /** One cell of a stored workbook with nothing cut, for a window that cut it: kept, as above. */
  cellText(
    kind: FileKind,
    blob: string,
    at: { sheet?: string; row: number; col: number },
  ): Promise<CellTextPart> {
    return this.results.of('cellText', { kind, blob, ...at });
  }

  /** Following formulas from one cell of a comparison of two stored workbooks: kept, as above. */
  traceCell(args: {
    a: string;
    b: string;
    side: 'new' | 'old';
    sheet: string;
    r: number;
    c: number;
    outputs: Array<{ id: number; label: string; before: Pos | null; after: Pos | null }>;
    rowKeys?: readonly RowKey[];
  }): Promise<TracePart> {
    return this.results.of('traceCell', args);
  }

  /** "Find in this sheet" on a comparison of two stored workbooks: kept, as above. */
  findInComparison(args: {
    a: string;
    b: string;
    sheet: string;
    q: string;
    shown: number;
    countMost: number;
    rowKeys?: readonly RowKey[];
  }): Promise<FindPart> {
    return this.results.of('findInComparison', args);
  }

  // workspaces and files
  readonly createWorkspace = this.op(files.createWorkspace);
  readonly updateWorkspaceSettings = this.op(files.updateWorkspaceSettings);
  readonly addFile = this.op(files.addFile);

  // drafts and versions
  readonly startDraft = this.op(drafts.startDraft);
  readonly addDraftVersion = this.op(drafts.addDraftVersion);
  readonly editDraft = this.op(drafts.editDraft);
  readonly editDocDraft = this.op(drafts.editDocDraft);
  readonly previewRebase = this.op(rebasing.previewRebase);
  readonly rebaseDraft = this.op(rebasing.rebaseDraft);
  readonly rebaseConflict = this.op(rebasing.rebaseConflict);
  readonly closeDraft = this.op(drafts.closeDraft);

  // comparing versions
  readonly compareVersions = this.op(comparisons.compareVersions);
  readonly diffSummary = this.op(comparisons.diffSummary);
  readonly mapAnchorToVersion = this.op(comparisons.mapAnchorToVersion);
  readonly requestRowKeys = this.op(comparisons.requestRowKeys);
  readonly kindExamples = this.op(comparisons.kindExamples);
  readonly setRowKey = this.op(comparisons.setRowKey);

  // key outputs
  readonly keyOutputs = this.op(keyOutputs.keyOutputs);
  readonly addKeyOutput = this.op(keyOutputs.addKeyOutput);
  readonly removeKeyOutput = this.op(keyOutputs.removeKeyOutput);
  readonly outputImpact = this.op(keyOutputs.outputImpact);
  readonly outputPositions = this.op(keyOutputs.outputPositions);
  readonly outputValues = this.op(keyOutputs.outputValues);

  // change requests, reviews and comments
  readonly openChangeRequest = this.op(changeRequests.openChangeRequest);
  readonly setReviewers = this.op(changeRequests.setReviewers);
  readonly setDefaultReviewers = this.op(changeRequests.setDefaultReviewers);
  readonly review = this.op(changeRequests.review);
  readonly addComment = this.op(changeRequests.addComment);
  readonly resolveComment = this.op(changeRequests.resolveComment);
  readonly closeChangeRequest = this.op(changeRequests.closeChangeRequest);
  readonly reopenRefusal = this.op(changeRequests.reopenRefusal);

  // checks
  readonly runChecks = this.op(checks.runChecks);
  readonly rerunChecks = this.op(checks.rerunChecks);
  readonly latestChecks = this.op(checks.latestChecks);
  readonly reportCheck = this.op(checks.reportCheck);
  readonly expectedChecks = this.op(checks.expectedChecks);

  // merge rules and merging
  readonly approvalsOf = this.op(approvals.approvalsOf);
  readonly reviewVerdicts = this.op(approvals.reviewVerdicts);
  readonly mergeBlockers = this.op(mergeRules.mergeBlockers);
  readonly allBlockers = this.op(mergeRules.allBlockers);
  readonly crImpact = this.op(mergeRules.crImpact);
  readonly impactRule = this.op(mergeRules.impactRule);
  readonly computeMerge = this.op(mergePlan.computeMerge);
  readonly plannedWriter = this.op(mergePlan.plannedWriter);
  readonly mergeChecks = this.op(mergePlan.mergeChecks);
  readonly plannedNotCarried = this.op(mergePlan.plannedNotCarried);
  readonly knownNotCarried = this.op(mergePlan.knownNotCarried);
  readonly writerOf = this.op(mergePlan.writerOf);
  readonly interactionsOf = this.op(mergePlan.interactionsOf);
  readonly interactions = this.op(mergePlan.interactions);
  readonly merge = this.op(merging.merge);

  // history of Main
  readonly lockVersion = this.op(history.lockVersion);
  readonly tagVersion = this.op(history.tagVersion);
  readonly changesSince = this.op(history.changesSince);
  readonly blame = this.op(history.blame);

  // copies that leave and come back
  readonly stampedDownload = this.op(copies.stampedDownload);
  readonly placeCopy = this.op(copies.placeCopy);
  readonly draftFromCopy = this.op(copies.draftFromCopy);

  /**
   * Compute, in the background, what the pages of open change requests need
   * (models, diffs, merges, impact, interactions), so the first click on a
   * large workbook does not wait for it. A failure is logged and the page
   * reports it when opened.
   */
  async warmUp(): Promise<void> {
    for (const id of this.db.changeRequests.openIds()) {
      try {
        const cr = this.cr(id);
        const draft = this.draft(cr.draftId);
        await this.compareVersions(draft.baseVersionId, draft.headVersionId);
        await this.allBlockers(id);
        await this.plannedWriter(id);
        if (this.file(cr.fileId).kind === 'xlsx') await this.interactions(id);
      } catch (e) {
        this.log.warn('Could not prepare a change request', { crId: id, ...errorFields(e) });
      }
      await nextTick();
    }
  }
}
