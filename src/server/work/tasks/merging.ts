/**
 * Tasks of a three-way merge: the dry run, the file it would write, writing
 * and checking that file, and the formula interactions between the two sides.
 * The merge itself is kept in the worker's cache, so each of these computes it
 * once; only plain results go back to the request thread.
 */
import {
  type AnyModel,
  cone,
  dependents,
  engineFor,
  type FileKind,
  type MergeConflict,
  posKey,
  type SelfCheckResult,
  traceNotice,
  type WriteOutcome,
} from '../../../engine';
import type { Interactions, MergeTimeCheck } from '../../../shared/api/change-requests';
import { DocxMergeStats, type MergeStats, XlsxMergeStats } from '../../../shared/api/engine';
import { ContractBreach } from '../../log';
import { notGiven } from './comparing';
import { blobOf } from '../model-ref';
import { errorInfo } from '../../log';
import type { ErrorInfo } from '../protocol';
import { asWorkbook, type MergeKey, mergeId, type WorkContext } from './context';
import { locate, type OutputSpec } from './outputs';

export interface MergeSummary {
  conflicts: MergeConflict[];
  unresolved: MergeConflict[];
  /** the engine's, as it gave them */
  stats: MergeStats;
  /** what to know when a work budget made the merge coarser than usual (D14) */
  notices: string[];
}

/**
 * The engine's merge stats, as it gave them. The contract requires each
 * (MergeStats); stats without one are from an engine that counted otherwise.
 */
function statsOf(kind: FileKind, stats: Record<string, number>): MergeStats {
  const missing = notGiven('stats', kind === 'xlsx' ? XlsxMergeStats : DocxMergeStats, stats);
  if (missing.length) throw new ContractBreach('The merge', missing);
  return stats as MergeStats;
}

/** The three-way merge of a draft into Main, as a dry run. */
export async function merge(ctx: WorkContext, args: MergeKey): Promise<MergeSummary> {
  const result = await ctx.models.merged(args);
  return {
    conflicts: result.conflicts,
    unresolved: result.unresolved,
    stats: statsOf(args.kind, result.stats),
    notices: result.notices ?? [],
  };
}

/** Write the merged file for a merge whose conflicts are all decided; kept by `readBack`. */
async function write(ctx: WorkContext, key: MergeKey): Promise<WriteOutcome> {
  const result = await ctx.models.merged(key);
  const [base, main, branch] = await Promise.all([
    ctx.blobs.get(blobOf(key.base)),
    ctx.blobs.get(blobOf(key.main)),
    ctx.blobs.get(blobOf(key.head)),
  ]);
  return result.write({ base, main, branch }, { limits: ctx.limits });
}

/**
 * The written file, read back from its bytes, and the self-check on it: one
 * cache entry, so the writer's plan, the preview, the merge-time checks and the
 * merge write and read the file once between them. (Kept apart, the small
 * write was dropped from a full cache before the large read-back, and written
 * again: 19 s at the cell limit.)
 */
async function readBack(
  ctx: WorkContext,
  key: MergeKey,
): Promise<{ out: WriteOutcome; model: AnyModel; check: SelfCheckResult }> {
  return ctx.models.memo(`write:${mergeId(key)}:read`, async () => {
    const out = await write(ctx, key);
    const result = await ctx.models.merged(key);
    // check the bytes that will be stored, not the merge held in memory
    const model = await engineFor(key.kind).parse(out.buffer, { limits: ctx.limits });
    return { out, model, check: result.selfCheck(model) };
  });
}

/** The self-check of the file a merge would write: a merge it fails is refused. */
export async function selfCheck(ctx: WorkContext, args: MergeKey): Promise<SelfCheckResult> {
  return (await readBack(ctx, args)).check;
}

/** Which writer a merge would use, and what to know about the file it would write. */
export async function plannedWrite(
  ctx: WorkContext,
  args: MergeKey,
): Promise<Pick<WriteOutcome, 'writer' | 'notices' | 'reason'>> {
  const { out } = await readBack(ctx, args);
  return { writer: out.writer, notices: out.notices, reason: out.reason };
}

/**
 * Write the merged file, read it back and compare it with both sides (the
 * self-check). It is stored only when the check passes. The writer's notices
 * already include the merge's own.
 */
export async function writeMerge(
  ctx: WorkContext,
  args: MergeKey,
): Promise<{
  blob: string | null;
  size: number;
  writer: WriteOutcome['writer'];
  notices: string[];
  lost: string[];
  notRecalculated: string[];
  check: SelfCheckResult;
}> {
  const { out, model, check } = await readBack(ctx, args);
  const blob = check.ok ? await ctx.blobs.put(out.buffer) : null;
  if (blob) await ctx.models.memo(`model:${args.kind}:${blob}`, () => Promise.resolve(model));
  return {
    blob,
    size: out.buffer.length,
    writer: out.writer,
    notices: out.notices,
    lost: out.lost ?? [],
    notRecalculated: out.notRecalculated ?? [],
    check,
  };
}

/**
 * Built-in checks that are about the writing itself, so they run at merge
 * time too: on Main's version and the merged file read back from the bytes
 * the writer made. The rest look at what the draft changed, which the
 * change request's own checks covered.
 */
export const MERGE_TIME_CHECKS: readonly string[] = ['xlsx.nothing-lost'];

/** Run the merge-time checks on Main and the file this merge writes; a check that throws has failed. */
export async function mergeChecks(
  ctx: WorkContext,
  args: MergeKey,
): Promise<{ outcomes: MergeTimeCheck[]; crashed: Array<{ key: string } & ErrorInfo> }> {
  const engine = engineFor(args.kind);
  const checks = engine.checks.filter((c) => MERGE_TIME_CHECKS.includes(c.key));
  if (!checks.length) return { outcomes: [], crashed: [] };
  const [base, { model: head }] = await Promise.all([
    ctx.models.model(args.kind, args.main),
    readBack(ctx, args),
  ]);
  const diff = engine.diff(base as never, head as never);
  const crashed: Array<{ key: string } & ErrorInfo> = [];
  const outcomes = checks.map((check): MergeTimeCheck => {
    try {
      const found = check.run({ kind: args.kind, base, head, diff } as never);
      return { key: check.key, name: check.name, ...found };
    } catch (error) {
      crashed.push({ key: check.key, ...errorInfo(error) });
      const summary = 'The check could not finish.';
      return { key: check.key, name: check.name, status: 'failed', summary, findings: [] };
    }
  });
  return { outcomes, crashed };
}

/**
 * For workbooks: changes that do not overlap but interact through formulas,
 * and key outputs that both sides' changes feed. The pairs are found from the
 * areas formulas read, which no budget stops; which key outputs both sides
 * feed needs every link traced, so when the merged workbook is beyond the
 * formula budget `sharedOutputs` is empty and `notice` says why (never an
 * empty answer, or null, that hides it).
 */
export async function interactions(
  ctx: WorkContext,
  args: { merge: MergeKey; outputs: OutputSpec[] },
): Promise<Interactions | null> {
  const result = await ctx.models.merged(args.merge);
  if (!result.interactions || !result.changedBy) return null;
  const skipped = result.interactionsSkipped;
  if (skipped) return { pairs: [], sharedOutputs: [], notice: skipped };
  const pairs = result.interactions();
  const merged = asWorkbook(result.model);
  const notice = args.outputs.length ? traceNotice(merged) : null;
  if (notice) return { pairs, sharedOutputs: [], notice };
  const deps = dependents(merged);
  const fedByMain = cone(deps, result.changedBy.main);
  const fedByBranch = cone(deps, result.changedBy.branch);
  const located = await locate(ctx, args.outputs, merged);
  const sharedOutputs = args.outputs.flatMap((o) => {
    const at = located.get(o.id);
    if (!at) return [];
    const cell = posKey({ sheet: at.sheet, r: at.r, c: at.c });
    return fedByMain.has(cell) && fedByBranch.has(cell) ? [o.label] : [];
  });
  if (!pairs.length && !sharedOutputs.length) return null;
  return { pairs, sharedOutputs };
}
