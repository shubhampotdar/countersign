/**
 * The workflow layer: workspaces, files, drafts (branches), versions
 * (commits), change requests (pull requests), reviews, comments, checks and
 * merging. File-type specifics live behind `FileEngine` (src/engine).
 *
 * `Workflow` is the one object the API routes, the seed scripts and the
 * tests use. It holds the shared core (database, blob storage, check runner,
 * caches) and exposes the operations, which live one concern per file in
 * this folder as plain functions of that core.
 */
import type { FileKind, ModelOf } from '../../engine';
import type { CheckRunner } from '../checks/CheckRunner';
import type { Db } from '../db';
import type {
  ChangeRequestRow,
  DraftRow,
  FileRow,
  UserRow,
  VersionRow,
  WorkspaceRow,
} from '../rows';
import type { StorageAdapter } from '../storage/StorageAdapter';
import * as changeRequests from './change-requests';
import * as checks from './checks';
import * as comparisons from './comparisons';
import * as copies from './copies';
import type { WorkflowCore } from './core';
import * as drafts from './drafts';
import * as files from './files';
import * as history from './history';
import * as keyOutputs from './key-outputs';
import * as merging from './merge';
import * as mergePlan from './merge-plan';
import * as mergeRules from './merge-rules';
import { ModelCache } from './model-cache';
import { Records } from './records';

export type { ImpactReport } from './key-outputs';
export type { MergePlan } from './merge-plan';

/** Yield to the event loop between change requests, so warming up never delays a request. */
const nextTick = (): Promise<void> => new Promise((resolve) => setImmediate(resolve));

export class Workflow {
  readonly records: Records;
  readonly models: ModelCache;
  private readonly core: WorkflowCore;

  constructor(
    readonly db: Db,
    readonly storage: StorageAdapter,
    readonly runner: CheckRunner,
    /** pass one to share parsed models with the check runner */
    models: ModelCache = new ModelCache(storage),
  ) {
    this.records = new Records(db);
    this.models = models;
    this.core = { db, storage, runner, records: this.records, models: this.models };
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

  /** The parsed model of a stored file (cached). */
  model<K extends FileKind>(kind: K, blob: string): Promise<ModelOf<K>> {
    return this.models.get(kind, blob);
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
  readonly closeDraft = this.op(drafts.closeDraft);

  // comparing versions
  readonly compareVersions = this.op(comparisons.compareVersions);
  readonly diffSummary = this.op(comparisons.diffSummary);
  readonly mapAnchorToVersion = this.op(comparisons.mapAnchorToVersion);
  readonly kindExamples = this.op(comparisons.kindExamples);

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
  readonly review = this.op(changeRequests.review);
  readonly addComment = this.op(changeRequests.addComment);
  readonly resolveComment = this.op(changeRequests.resolveComment);
  readonly closeChangeRequest = this.op(changeRequests.closeChangeRequest);

  // checks
  readonly runChecks = this.op(checks.runChecks);
  readonly latestChecks = this.op(checks.latestChecks);

  // merge rules and merging
  readonly reviewState = this.op(mergeRules.reviewState);
  readonly mergeBlockers = this.op(mergeRules.mergeBlockers);
  readonly allBlockers = this.op(mergeRules.allBlockers);
  readonly crImpact = this.op(mergeRules.crImpact);
  readonly impactRule = this.op(mergeRules.impactRule);
  readonly computeMerge = this.op(mergePlan.computeMerge);
  readonly plannedWriter = this.op(mergePlan.plannedWriter);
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
    const open = this.db.all<{ id: number }>(
      "SELECT id FROM change_requests WHERE status = 'open' ORDER BY id DESC",
    );
    for (const { id } of open) {
      try {
        const cr = this.cr(id);
        const draft = this.draft(cr.draft_id);
        await this.compareVersions(draft.base_version_id, draft.head_version_id);
        await this.allBlockers(id);
        await this.plannedWriter(id);
        if (this.file(cr.file_id).kind === 'xlsx') await this.interactions(id);
      } catch (e) {
        console.warn(`Could not prepare change request ${id}:`, e);
      }
      await nextTick();
    }
  }
}
