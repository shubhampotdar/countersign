/**
 * Tasks of a three-way merge: the dry run, the file it would write, writing
 * and checking that file, and the formula interactions between the two sides.
 * The merge itself is kept in the worker's cache, so each of these computes it
 * once; only plain results go back to the request thread.
 */
import type { CombinedParagraph } from '../../bounds';
import { createHash } from 'node:crypto';
import {
  type AnyModel,
  applyEditsDetailed,
  applyParagraphEdits,
  type CellEdit,
  cone,
  type DocModel,
  type EngineMergeResult,
  dependents,
  engineFor,
  type FileKind,
  type MergeConflict,
  type ParagraphEdit,
  posKey,
  type Resolutions,
  type SelfCheckResult,
  traceNotice,
  type WriteOutcome,
} from '../../../engine';
import type { SheetDiff } from '../../../engine/xlsx/diff';
import { quoteSheetName } from '../../../engine/xlsx/a1';
import { markNotRecalculated } from '../../../engine/xlsx/recalc';
import { marksOfModel } from './marks';
import type { Interactions, MergeTimeCheck } from '../../../shared/api/change-requests';
import { DocxMergeStats, type MergeStats, XlsxMergeStats } from '../../../shared/api/engine';
import { ContractBreach } from '../../log';
import { type Matching, notGiven, rowMatching } from './comparing';
import { blobOf } from '../model-ref';
import { errorInfo } from '../../log';
import type { ErrorInfo } from '../protocol';
import {
  asWorkbook,
  jsonBytes,
  type MergeKey,
  mergeId,
  type ModelRef,
  refusingWith,
  type WorkContext,
  rowKeysId,
} from './context';
import type { RowKey } from '../../../shared/api/files';
import { locate, type OutputSpec } from './outputs';

export interface MergeSummary {
  conflicts: MergeConflict[];
  unresolved: MergeConflict[];
  /** the engine's, as it gave them */
  stats: MergeStats;
  /** what to know when a work budget made the merge coarser than usual (D14) */
  notices: string[];
  /**
   * a document merge's: the paragraphs it combined from both sides' edits, where each is in the
   * merged file and its whole text; absent when it combined none
   */
  combined?: CombinedParagraph[];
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
    ...combinedBy(result),
  };
}

/** The paragraphs a document merge combined (DocMergeResult.combined), when it combined any. */
function combinedBy(merged: EngineMergeResult<AnyModel>): { combined?: CombinedParagraph[] } {
  const { combined } = merged as EngineMergeResult<AnyModel> & { combined?: CombinedParagraph[] };
  return combined?.length ? { combined: combined.map(({ block, text }) => ({ block, text })) } : {};
}

/**
 * Write the merged file for a merge whose conflicts are all decided, by `result`: the merge
 * that writes it keeps its verdict on the file, for its own self-check (`readBack`).
 */
async function write(
  ctx: WorkContext,
  key: MergeKey,
  result: EngineMergeResult<AnyModel>,
): Promise<WriteOutcome> {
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
    // one merge result writes the file and checks it: only the result that wrote a file holds its
    // verdict, and one asked for again (dropped from the cache meanwhile) would hold none
    const result = await ctx.models.merged(key);
    const out = await write(ctx, key, result);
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
 * already include the merge's own. A workbook's says how its comparison (the
 * draft's start to the version reviewed) matched rows, for its record: worked
 * out here, so no merge is written without it.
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
  matched?: Matching;
}> {
  const { out, model, check } = await readBack(ctx, args);
  const matched =
    args.kind === 'xlsx' ? await rowMatching(ctx, { base: args.base, head: args.head }) : undefined;
  const blob = check.ok ? await ctx.blobs.put(out.buffer) : null;
  // kept as the stored file's model only when it carries no verdict of this merge: the engine sets
  // that on the model itself, and the same bytes read later as a plain file, or written by
  // another merge, are not this merge
  if (blob && !carriesVerdict(model))
    await ctx.models.memo(`model:${args.kind}:${blob}`, () => Promise.resolve(model));
  return {
    blob,
    size: out.buffer.length,
    writer: out.writer,
    notices: out.notices,
    lost: out.lost ?? [],
    notRecalculated: out.notRecalculated ?? [],
    check,
    ...(matched ? { matched } : {}),
  };
}

/** Whether a model read back from a merge's file holds that merge's verdict on it. */
function carriesVerdict(model: AnyModel): boolean {
  return ['unmerged', 'faults', 'wayThrough'].some((field) => field in model);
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
  // compared as every comparison of the file is, by its row keys (E5)
  const diff = engine.diff(
    base as never,
    head as never,
    args.rowKeys?.length ? { rowKeys: args.rowKeys } : {},
  );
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

/**
 * A workbook's conflicts other than a single cell's that a merged-file diff looks for, each by
 * one more merge: decided ones first, then undecided ones. The rest are named as not placed. A
 * document's are all placed from the merge itself (placedBy), with no merge of their own.
 */
export const DECISIONS_TRACED = 20;

/**
 * A conflict, as a merged-file diff needs it. `tryWith`, for one not decided: an option other
 * than Main's, whose merge shows where the conflict sits (null when it offers none).
 */
export interface ConflictAt {
  id: string;
  kind: MergeConflict['kind'];
  sheet: string;
  location: string;
  tryWith?: string | null;
}

/** Where one conflict is in the merged file (DecidedPlace). */
export interface Place {
  conflictId: string;
  sheet?: string;
  cells?: string[];
  block?: number;
}

/** A single cell's conflict, at its own address in the merged file. */
const cellsOf = (c: ConflictAt): Place => ({
  conflictId: c.id,
  sheet: c.sheet,
  cells: [c.location],
});

/**
 * For each conflict of a document's merge, the merged blocks its outcome occupies: what its
 * decision put there, or what stands in for one not decided yet (Main's version where it has
 * one). The engine gives it with the merge (DocMergeResult.placed), so placing a conflict costs
 * no merge of its own; undefined from an engine that does not give it.
 */
function placedBy(merged: EngineMergeResult<AnyModel>): Record<string, number[]> | undefined {
  return (merged as EngineMergeResult<AnyModel> & { placed?: Record<string, number[]> }).placed;
}

/** Every conflict of a document placed from the merge's own record of where each one wrote. */
function placeFrom(
  placed: Record<string, number[]>,
  decided: ConflictAt[],
  undecided: ConflictAt[],
): { decided: Place[]; undecided: Place[]; unplaced: string[] } {
  const unplaced: string[] = [];
  const at = (c: ConflictAt): Place[] => {
    const blocks = placed[c.id] ?? [];
    if (!blocks.length) unplaced.push(c.id);
    return blocks.map((block) => ({ conflictId: c.id, block }));
  };
  return { decided: decided.flatMap(at), undecided: undecided.flatMap(at), unplaced };
}

/** A merged-file diff, its large parts as JSON to be sent on as they are. */
export interface MergedDiffParts {
  /** the sheet asked for is not one of the comparison's */
  noSuchSheet?: true;
  diff: Uint8Array;
  before: Uint8Array;
  after: Uint8Array;
  sheets: Array<{ name: string; status: SheetDiff['status']; changes: number }>;
  /** the sheet shown, as the merged file names it, and as the compared side names it */
  sheet: string | null;
  beforeSheet: string | null;
  decided: Place[];
  undecided: Place[];
  /** conflicts of the view shown that are in neither list, decided or not */
  unplaced: string[];
  notRecalculated: string[];
}

/**
 * The merged file of `after` (a merge, or a stored file when Main has not moved) compared with
 * `against`, a workbook one sheet at a time, and where each conflict is in it, decided or not.
 * A single cell's conflict is placed by its own address, and every conflict of a document where
 * the merge says its outcome sits (placedBy): a decision where it wrote, keeping Main's too, an
 * undecided one where Main's stands in for it. Any other is placed by one more merge, at most
 * DECISIONS_TRACED of them: a decided one where the merge differs from the merge without
 * that decision (Main's for now), so one that keeps Main's is found nowhere; an undecided one
 * where the merge differs from the merge with it decided another way. Every conflict of the
 * view not placed is named in `unplaced`.
 */
export async function mergedDiff(
  ctx: WorkContext,
  args: {
    kind: FileKind;
    against: string;
    after: ModelRef;
    sheet?: string;
    decided: ConflictAt[];
    undecided: ConflictAt[];
  },
): Promise<MergedDiffParts> {
  const { models } = ctx;
  const before = await models.model(args.kind, args.against);
  const key = 'merge' in args.after ? args.after.merge : null;
  const after = key
    ? (await models.merged(key)).model
    : await models.model(args.kind, blobRef(args.after));
  /** the merge with one decision taken away (Main's for now) or made (`to`) */
  const changedBy = async (id: string, to: string | null): Promise<AnyModel> => {
    if (!key) throw new Error('A conflict needs a merge');
    const { [id]: _left, ...rest } = key.resolutions;
    const resolutions = to === null ? rest : { ...rest, [id]: to };
    return (await models.merged({ ...key, resolutions })).model;
  };
  /** the decided and undecided conflicts of the view, placed where they can be */
  const place = async (
    inView: (c: ConflictAt) => boolean,
    find: (c: ConflictAt, other: AnyModel, decided: boolean) => Place[],
  ) => {
    const decided: Place[] = [];
    const undecided: Place[] = [];
    const unplaced: string[] = [];
    for (const c of args.decided) if (inView(c) && c.kind === 'cell') decided.push(cellsOf(c));
    for (const c of args.undecided) if (inView(c) && c.kind === 'cell') undecided.push(cellsOf(c));
    const others = [
      ...args.decided.filter((c) => inView(c) && c.kind !== 'cell').map((c) => ({ c, done: true })),
      ...args.undecided
        .filter((c) => inView(c) && c.kind !== 'cell')
        .map((c) => ({ c, done: false })),
    ];
    for (const [i, { c, done }] of others.entries()) {
      const tryWith = done ? null : (c.tryWith ?? null);
      const places =
        i < DECISIONS_TRACED && (done || tryWith !== null)
          ? find(c, await changedBy(c.id, tryWith), done)
          : [];
      if (!places.length) unplaced.push(c.id);
      else (done ? decided : undecided).push(...places);
    }
    return { decided, undecided, unplaced };
  };
  if (args.kind === 'docx') {
    const docx = engineFor('docx');
    const fromMerge = key ? placedBy(await models.merged(key)) : undefined;
    const placed = fromMerge
      ? placeFrom(fromMerge, args.decided, args.undecided)
      : await place(
          () => true,
          (c, other, decided) =>
            // decided: the merge without it → this one; undecided: this one → the merge with it
            (decided
              ? docx.diff(asDocument(other), asDocument(after))
              : docx.diff(asDocument(after), asDocument(other))
            ).blocks.flatMap((b) => {
              const index = decided ? b.newIndex : b.oldIndex;
              return b.status !== 'same' && index !== null
                ? [{ conflictId: c.id, block: index }]
                : [];
            }),
        );
    return {
      diff: jsonBytes(docx.diff(asDocument(before), asDocument(after))),
      before: jsonBytes(before),
      after: jsonBytes(after),
      sheets: [],
      sheet: null,
      beforeSheet: null,
      ...placed,
      notRecalculated: [],
    };
  }
  const a = asWorkbook(before);
  const b = asWorkbook(after);
  const diff = models.workbookDiff(a, b);
  const sheets = diff.sheets.map((d) => ({
    name: d.newName ?? d.oldName ?? '',
    status: d.status,
    changes: d.counts.changes ?? d.changes.length + d.structural.length,
  }));
  const asked = args.sheet === undefined ? -1 : sheets.findIndex((x) => x.name === args.sheet);
  if (args.sheet !== undefined && asked < 0) return { noSuchSheet: true, ...EMPTY_PARTS };
  const first = Math.max(
    0,
    sheets.findIndex((x) => x.status !== 'unchanged'),
  );
  const shown = diff.sheets[asked < 0 ? first : asked];
  if (!shown) return EMPTY_PARTS;
  const name = shown.newName ?? shown.oldName ?? '';
  const beforeSheet = shown.oldIndex === undefined ? undefined : a.sheets[shown.oldIndex];
  const afterSheet = shown.newIndex === undefined ? undefined : b.sheets[shown.newIndex];
  const prefix = `${quoteSheetName(name)}!`;
  const notRecalculated = (diff.notRecalculated ?? []).filter((at) => at.startsWith(prefix));
  const placed = await place(
    (c) => c.sheet === name,
    (c, other, decided) => {
      const found = decided
        ? models.workbookDiff(asWorkbook(other), b)
        : models.workbookDiff(b, asWorkbook(other));
      const there = found.sheets.find((d) => (decided ? d.newName : d.oldName) === name);
      const cells = there?.changes.map((ch) => (decided ? ch.newAddr : ch.oldAddr)) ?? [];
      return cells.length ? [{ conflictId: c.id, sheet: name, cells }] : [];
    },
  );
  return {
    diff: jsonBytes({ ...diff, sheets: [shown], notRecalculated }),
    before: jsonBytes({ ...a, sheets: beforeSheet ? [beforeSheet] : [] }),
    after: jsonBytes({ ...b, sheets: afterSheet ? [afterSheet] : [] }),
    sheets,
    sheet: name,
    beforeSheet: beforeSheet?.name ?? null,
    ...placed,
    notRecalculated,
  };
}

const EMPTY_PARTS: MergedDiffParts = {
  diff: new Uint8Array(),
  before: new Uint8Array(),
  after: new Uint8Array(),
  sheets: [],
  sheet: null,
  beforeSheet: null,
  decided: [],
  undecided: [],
  unplaced: [],
  notRecalculated: [],
};

function blobRef(ref: ModelRef): string {
  if (!('blob' in ref)) throw new Error('Expected a stored file');
  return ref.blob;
}

function asDocument(model: AnyModel): DocModel {
  if (!('blocks' in model)) throw new Error('Expected a document model');
  return model;
}

/** What a rebase works out, before anything is stored. */
export interface RebaseWorked {
  /** the merge's conflicts, with the decisions sent; none when the edits were made on the newest */
  conflicts: MergeConflict[];
  /** the conflicts found without any decision, when decisions were sent: what may be decided */
  offered: MergeConflict[] | null;
  /** what writing the edits and the merge have to say */
  notices: string[];
}

/**
 * Edits made on one version, put on a newer one, as a dry run: the edits are written in memory
 * and the merge (base the version they were made on, Main's side the newer, the draft's side the
 * edits) worked out on that, so nothing is stored. Each is kept in the worker's cache by what
 * it is of, the edits by their hash, so a preview asked again works out nothing again.
 */
export async function rebaseMerge(
  ctx: WorkContext,
  args: {
    kind: FileKind;
    editedOn: string;
    onto: string;
    edits: CellEdit[];
    blocks: ParagraphEdit[];
    resolutions: Resolutions;
    /** documents: `false` asks about two edits to different sentences of one paragraph (MergeKey) */
    combineWords?: false;
    /** workbooks: the columns chosen to match rows by, for both alignments (MergeKey) */
    rowKeys?: readonly RowKey[];
  },
): Promise<RebaseWorked> {
  const { models } = ctx;
  const engine = engineFor(args.kind);
  const editsHash = createHash('sha256')
    .update(JSON.stringify(args.kind === 'xlsx' ? args.edits : args.blocks))
    .digest('hex');
  const headKey = `rebase:${args.kind}:${args.editedOn}:${editsHash}`;
  const head = await models.memo(headKey, async () => {
    const source = await ctx.blobs.get(blobOf(args.editedOn));
    if (args.kind === 'xlsx') {
      const out = await refusingWith('The edits could not be applied to the workbook.', () =>
        applyEditsDetailed(source, args.edits, { limits: ctx.limits }),
      );
      const model = asWorkbook(await engine.parse(out.buffer, { limits: ctx.limits }));
      const marks = await marksOfModel(
        ctx,
        () => Promise.resolve(model),
        [args.editedOn],
        out.notRecalculated ?? [],
      );
      return { model: markNotRecalculated(model, marks) as AnyModel, notices: out.notices };
    }
    const out = await refusingWith('The edits could not be applied to the document.', () =>
      applyParagraphEdits(source, args.blocks, { limits: ctx.limits }),
    );
    return { model: await engine.parse(out, { limits: ctx.limits }), notices: [] as string[] };
  });
  if (args.editedOn === args.onto) return { conflicts: [], offered: null, notices: head.notices };
  const [base, main] = await Promise.all([
    models.model(args.kind, args.editedOn),
    models.model(args.kind, args.onto),
  ]);
  const mergeWith = (resolutions: Resolutions) =>
    models.memo(
      `${headKey}:onto:${args.onto}:${JSON.stringify(resolutions)}${args.combineWords === false ? ':words-apart' : ''}${args.rowKeys?.length ? `:keys:${rowKeysId(args.rowKeys)}` : ''}`,
      async () =>
        engine.merge(base, main, head.model, resolutions, {
          limits: ctx.limits,
          ...(args.combineWords === false ? { combineWords: false } : {}),
          ...(args.rowKeys?.length ? { rowKeys: args.rowKeys } : {}),
        }),
    );
  const merged = await mergeWith(args.resolutions);
  const offered = Object.keys(args.resolutions).length ? (await mergeWith({})).conflicts : null;
  return {
    conflicts: merged.conflicts,
    offered,
    notices: [...new Set([...head.notices, ...(merged.notices ?? [])])],
  };
}
