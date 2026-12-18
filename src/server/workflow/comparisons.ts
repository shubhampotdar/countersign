/**
 * Comparing two versions of a file. The full diff is computed by an engine
 * task and kept, as JSON, with the results; its counts and one-line summary are also stored
 * in `diff_summaries`, so lists of change requests and versions do not have
 * to parse every file to say what changed.
 */
import { createHash } from 'node:crypto';
import type { Anchor, FileKind } from '../../engine';
import { modelRef } from '../work/model-ref';
import { DOCX_KINDS, kindCounts, XLSX_KINDS } from '../../shared/kinds';
import { HttpError } from '../errors';
import type { DiffSummary } from '../../shared/api/records';
import type { KindExample } from '../../shared/api/workspaces';
import { DocCounts, type DiffCounts, WorkbookCounts } from '../../shared/api/engine';
import {
  attempt,
  CHANGES_NOT_CHECKED,
  COUNTED_EARLIER,
  NOT_COMPARED_YET,
  readRefusal,
} from './read-refusals';
import type { WorkflowCore } from './core';
import type { Db } from '../db';
import { stillAllowed } from '../work/request-context';
import { MAX_ROW_KEYS, type RowKey } from '../../shared/api/files';

/**
 * Version of the stored diff summaries. Change it when the diff engine starts
 * counting differently, so summaries stored by the old engine are ignored.
 */
// diff-4: counts carry `items` and `changes`
// diff-5: `changes` is the engine's count of what its comparison lists (tables, sheets, also different)
// diff-6: every count the engine's, each required (lines added at the end, edits, items, also different)
// diff-7: each sheet says how its rows were matched (rowMatching); summaries recomputed with it
// (row keys, E5, left summaries made without keys as they were: one made with keys is kept by
// them too, summaryVersion)
// tests/server/diff-summary-version.test.ts fails when the engine's summaries change and this does not
export const DIFF_SUMMARY_VERSION = 'diff-7';

/**
 * Version of the summaries made with row keys, on top of DIFF_SUMMARY_VERSION: only a keyed
 * comparison moves records, so only its summaries changed when the engine began to say so.
 * k2: summaries end with the records moved ("3 records moved (1 edited)"), and counts carry
 * rowsMoved and rowsMovedEdited
 */
const KEYED_SUMMARY_VERSION = 'k2';

/**
 * What a comparison's stored summary is kept by besides its two files: the engine's counting
 * and the file's row keys (R3), which change what is matched to what. With no keys, the version
 * alone, so summaries stored before keys were kept still serve; with keys, the version, the keyed
 * one (KEYED_SUMMARY_VERSION) and a digest of them, in any letters and order.
 */
export function summaryVersion(keys: readonly RowKey[]): string {
  if (!keys.length) return DIFF_SUMMARY_VERSION;
  const canonical = keys
    .map((k) => `${k.sheet.toLowerCase()}\t${k.column}`)
    .toSorted()
    .join('\n');
  return `${DIFF_SUMMARY_VERSION}+${KEYED_SUMMARY_VERSION}+${createHash('sha256').update(canonical).digest('hex').slice(0, 16)}`;
}

/**
 * Whether the engine's comparison takes row keys (E5): it does, so every task comparing a file's
 * versions is given the file's keys (keysFor). Were it false, a key picked would be kept but
 * change no comparison, and nothing would say rows were matched by it.
 */
const ENGINE_TAKES_ROW_KEYS = true;

/**
 * The row keys a comparison of this file is made with: the file's, once the engine takes them,
 * and none before. Every comparison, stored summary, merge record and evidence pack goes by
 * this, never by the setting alone.
 */
export function rowKeysInUse(db: Db, fileId: number): RowKey[] {
  return ENGINE_TAKES_ROW_KEYS ? db.rowKeys.of(fileId) : [];
}

/**
 * What a task comparing versions of this file is given so it matches rows by the file's keys:
 * `{ rowKeys }`, or nothing when it has none, so a task asked without keys is the same task it
 * always was (and kept as it was).
 */
export function keysFor(db: Db, fileId: number): { rowKeys?: RowKey[] } {
  const keys = rowKeysInUse(db, fileId);
  return keys.length ? { rowKeys: keys } : {};
}

/**
 * The row keys a change request's comparisons are made by, and whether they are fixed: a merged
 * request's are those its merge went by (for one recorded before they were kept, the key columns
 * its record says a person chose), never the file's today; any other request's are the file's,
 * which may still be changed (setting one dismisses the approvals standing, setRowKey).
 */
export function requestRowKeys(
  core: WorkflowCore,
  crId: number,
): { keys: RowKey[]; fixed: boolean } {
  const cr = core.records.cr(crId);
  const merge = cr.status === 'merged' ? core.db.merges.succeeded(crId) : undefined;
  if (!merge) return { keys: rowKeysInUse(core.db, cr.fileId), fixed: false };
  if (merge.rowKeys !== null) return { keys: JSON.parse(merge.rowKeys) as RowKey[], fixed: true };
  const matched = JSON.parse(merge.rowsMatchedByKey ?? '[]') as Array<{
    sheet: string;
    column: number;
    named?: boolean;
  }>;
  return {
    keys: matched.filter((m) => m.named).map(({ sheet, column }) => ({ sheet, column })),
    fixed: true,
  };
}

/**
 * Choose the column a sheet's rows are matched by when versions of a workbook are compared, or
 * with null, clear it. On the file's activity. Returns the file's keys.
 */
export function setRowKey(
  core: WorkflowCore,
  fileId: number,
  sheet: string,
  column: number | null,
  actor: string,
): RowKey[] {
  const { db, records } = core;
  const file = records.file(fileId);
  if (file.kind !== 'xlsx')
    throw new HttpError('invalid_request', 'Rows are matched by a column in workbooks only.');
  db.tx(() => {
    stillAllowed();
    const was = db.rowKeys.for(fileId, sheet);
    if (column !== null && was === null && db.rowKeys.of(fileId).length >= MAX_ROW_KEYS)
      throw new HttpError(
        'invalid_request',
        `A file keeps the row keys of at most ${MAX_ROW_KEYS} sheets.`,
        { fields: [{ path: 'sheet', message: 'one sheet too many' }] },
      );
    db.rowKeys.set(fileId, sheet, column);
    if (was === column) return;
    records.event(
      'file.row_key',
      actor,
      { workspace: file.workspaceId, file: fileId },
      { sheet, column, previousColumn: was },
    );
    // the comparisons approved matched rows by the old key: a merge by the new one would pair
    // other records, so what was approved is asked for again (approvals.ts counts none given
    // under other keys, whatever changed them)
    for (const crId of db.changeRequests.openIdsOfFile(fileId)) {
      const users = db.reviews.dismissApprovals(
        crId,
        'The file’s row key was changed after the approval, so its rows are matched differently.',
      );
      if (users.length)
        records.event(
          'cr.approvals_dismissed',
          actor,
          { workspace: file.workspaceId, file: fileId, cr: crId },
          { users, reason: 'The file’s row key was changed after approval.' },
        );
    }
  });
  return db.rowKeys.of(fileId);
}

/** When picking an example change request for a kind of change: open ones first... */
const OPEN_EXAMPLE_BONUS = 100;
/** ...then the one with the fewest kinds of change in it, the most focused example. */
const FOCUSED_EXAMPLE_WEIGHT = 50;

/** Two versions compared: what changed, in counts and one line, and the whole diff as JSON. */
export interface Comparison {
  /** the engine's counts, as it gave them */
  counts: DiffCounts;
  summary: string;
  /** the engine's diff, as JSON to send on as it is */
  json: Uint8Array;
}

/** The diff of two versions of the same file. */
export async function compareVersions(
  core: WorkflowCore,
  fromId: number,
  toId: number,
  /** the row keys to compare by, read once by a caller that must use one set throughout (a merge) */
  keys?: readonly RowKey[],
): Promise<Comparison> {
  const { db, records } = core;
  const a = records.version(fromId);
  const b = records.version(toId);
  if (a.fileId !== b.fileId)
    throw new HttpError('invalid_request', 'Versions belong to different files.');
  const kind = records.file(a.fileId).kind;
  const by = keys ?? rowKeysInUse(db, a.fileId);
  const kept = summaryVersion(by);
  const found = await core.results.of('diff', {
    kind,
    a: modelRef(a),
    b: modelRef(b),
    ...(by.length ? { rowKeys: by } : {}),
  });
  if (!db.diffSummaries.get(a.blob, b.blob, kept))
    db.diffSummaries.put({
      aBlob: a.blob,
      bBlob: b.blob,
      engine: kept,
      counts: JSON.stringify(found.counts),
      summary: found.summary,
    });
  return found;
}

/**
 * Counts and summary of what changed between two versions; read from the
 * database when known. Lists and pages read it, so a comparison the engine
 * cannot make is said (`refusal`), never thrown. A list does not wait
 * (`wait: false`): it says what is stored or already known, and that the
 * rest is not compared yet.
 */
export async function diffSummary(
  core: WorkflowCore,
  fromId: number,
  toId: number,
  options: { wait?: boolean } = {},
): Promise<DiffSummary> {
  const { db, records } = core;
  const a = records.version(fromId);
  const b = records.version(toId);
  const kind = records.file(a.fileId).kind;
  if (a.blob === b.blob) return { kind, counts: null, summary: 'No changes yet', refusal: null };
  const stored = db.diffSummaries.get(a.blob, b.blob, summaryVersion(rowKeysInUse(db, a.fileId)));
  if (stored)
    return { kind, counts: JSON.parse(stored.counts), summary: stored.summary, refusal: null };
  if (options.wait === false) {
    const known = core.results.known('diff', {
      kind,
      a: modelRef(a),
      b: modelRef(b),
      ...keysFor(db, a.fileId),
    });
    if (known?.ok)
      return {
        kind,
        counts: { ...known.value.counts },
        summary: known.value.summary,
        refusal: null,
      };
    const refusal = known && readRefusal(known.error, CHANGES_NOT_CHECKED);
    if (refusal) return { kind, counts: null, summary: refusal.message, refusal };
    // counted before the comparison changed: that, said to be earlier, rather than nothing; only
    // in the shape the contract has now (an older engine's counts lack what lists show)
    const earlier = db.diffSummaries
      .earlier(a.blob, b.blob)
      .map((row) => ({ ...row, counts: countsAsNow(kind, row.counts) }))
      .find((row) => row.counts !== null);
    if (earlier)
      return {
        kind,
        counts: earlier.counts,
        summary: earlier.summary,
        refusal: COUNTED_EARLIER,
        earlier: true,
      };
    return { kind, counts: null, summary: NOT_COMPARED_YET.message, refusal: NOT_COMPARED_YET };
  }
  const found = await attempt(core.log, 'Comparing the versions', CHANGES_NOT_CHECKED, () =>
    compareVersions(core, fromId, toId),
  );
  if (!found.ok)
    return { kind, counts: null, summary: found.refusal.message, refusal: found.refusal };
  return { kind, counts: { ...found.value.counts }, summary: found.value.summary, refusal: null };
}

/** Follow a comment's anchor from the version it was written on to a later one. */
export async function mapAnchorToVersion(
  core: WorkflowCore,
  kind: FileKind,
  fromVersionId: number,
  toVersionId: number,
  anchor: Anchor,
): Promise<Anchor | null> {
  if (fromVersionId === toVersionId) return anchor;
  const { records } = core;
  const from = records.version(fromVersionId);
  const b = records.version(toVersionId).blob;
  return core.results.of('mapAnchor', {
    kind,
    a: from.blob,
    b,
    anchor,
    ...keysFor(core.db, from.fileId),
  });
}

/**
 * For each kind of change, the change request that shows it best (open ones
 * first, then the one most focused on that kind), so a first-time viewer can
 * go straight to "a formula change" or "a deleted column". Reads only the
 * stored summaries, so it never parses a file.
 */
export function kindExamples(core: WorkflowCore): KindExample[] {
  // each change request by the summary of the row keys its file's comparisons are made with
  const candidates = core.db.changeRequests
    .withStoredCounts(DIFF_SUMMARY_VERSION)
    .filter((c) => c.engine === summaryVersion(rowKeysInUse(core.db, c.fileId)));
  const withCounts = candidates.map((c) => ({ ...c, n: kindCounts(c.kind, JSON.parse(c.counts)) }));
  const examples: KindExample[] = [];
  for (const def of [...XLSX_KINDS, ...DOCX_KINDS]) {
    let best: { candidate: (typeof withCounts)[number]; n: number } | null = null;
    let bestScore = -1;
    for (const candidate of withCounts) {
      const n = candidate.n[def.key] ?? 0;
      if (!n) continue;
      const kindsPresent = Object.entries(candidate.n).filter(
        ([k, v]) => v && k !== 'recalc',
      ).length;
      // recalculated values come with almost every change, so focus does not count for them
      const focus = def.key === 'recalc' ? 0 : FOCUSED_EXAMPLE_WEIGHT / Math.max(1, kindsPresent);
      const score = (candidate.status === 'open' ? OPEN_EXAMPLE_BONUS : 0) + focus;
      if (score > bestScore) {
        best = { candidate, n };
        bestScore = score;
      }
    }
    if (best)
      examples.push({
        kind: def.key,
        crId: best.candidate.id,
        number: best.candidate.number,
        title: best.candidate.title,
        status: best.candidate.status,
        workspaceId: best.candidate.workspaceId,
        n: best.n,
      });
  }
  return examples;
}

/** Counts stored as JSON, if they have the shape a file of `kind`'s has now; null otherwise. */
function countsAsNow(kind: FileKind, stored: string): DiffCounts | null {
  let json: unknown;
  try {
    json = JSON.parse(stored);
  } catch {
    return null;
  }
  const parsed = (kind === 'xlsx' ? WorkbookCounts : DocCounts).safeParse(json);
  return parsed.success ? parsed.data : null;
}
