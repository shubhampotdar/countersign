/**
 * Comparing two versions of a file. The full diff is computed by an engine
 * task and kept, as JSON, with the results; its counts and one-line summary are also stored
 * in `diff_summaries`, so lists of change requests and versions do not have
 * to parse every file to say what changed.
 */
import type { Anchor, FileKind } from '../../engine';
import { modelRef } from '../work/model-ref';
import { DOCX_KINDS, kindCounts, XLSX_KINDS } from '../../shared/kinds';
import { HttpError } from '../errors';
import type { DiffSummary } from '../../shared/api/records';
import type { KindExample } from '../../shared/api/workspaces';
import type { DiffCounts } from '../../shared/api/engine';
import { attempt, CHANGES_NOT_CHECKED, NOT_COMPARED_YET, readRefusal } from './read-refusals';
import type { WorkflowCore } from './core';

/**
 * Version of the stored diff summaries. Change it when the diff engine starts
 * counting differently, so summaries stored by the old engine are ignored.
 */
// diff-4: counts carry `items` and `changes`
// diff-5: `changes` is the engine's count of what its comparison lists (tables, sheets, also different)
// diff-6: every count the engine's, each required (lines added at the end, edits, items, also different)
// diff-7: each sheet says how its rows were matched (rowMatching); summaries recomputed with it
const DIFF_SUMMARY_VERSION = 'diff-7';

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
): Promise<Comparison> {
  const { db, records } = core;
  const a = records.version(fromId);
  const b = records.version(toId);
  if (a.fileId !== b.fileId)
    throw new HttpError('invalid_request', 'Versions belong to different files.');
  const kind = records.file(a.fileId).kind;
  const found = await core.results.of('diff', { kind, a: modelRef(a), b: modelRef(b) });
  if (!db.diffSummaries.get(a.blob, b.blob, DIFF_SUMMARY_VERSION))
    db.diffSummaries.put({
      aBlob: a.blob,
      bBlob: b.blob,
      engine: DIFF_SUMMARY_VERSION,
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
  const stored = db.diffSummaries.get(a.blob, b.blob, DIFF_SUMMARY_VERSION);
  if (stored)
    return { kind, counts: JSON.parse(stored.counts), summary: stored.summary, refusal: null };
  if (options.wait === false) {
    const known = core.results.known('diff', { kind, a: modelRef(a), b: modelRef(b) });
    if (known?.ok)
      return {
        kind,
        counts: { ...known.value.counts },
        summary: known.value.summary,
        refusal: null,
      };
    const refusal = (known && readRefusal(known.error, CHANGES_NOT_CHECKED)) ?? NOT_COMPARED_YET;
    return { kind, counts: null, summary: refusal.message, refusal };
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
  const a = records.version(fromVersionId).blob;
  const b = records.version(toVersionId).blob;
  return core.results.of('mapAnchor', { kind, a, b, anchor });
}

/**
 * For each kind of change, the change request that shows it best (open ones
 * first, then the one most focused on that kind), so a first-time viewer can
 * go straight to "a formula change" or "a deleted column". Reads only the
 * stored summaries, so it never parses a file.
 */
export function kindExamples(core: WorkflowCore): KindExample[] {
  const candidates = core.db.changeRequests.withStoredCounts(DIFF_SUMMARY_VERSION);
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
