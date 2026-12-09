/**
 * Comparing two versions of a file. The full diff is computed by the file's
 * engine and kept in memory; its counts and one-line summary are also stored
 * in `diff_summaries`, so lists of change requests and versions do not have
 * to parse every file to say what changed.
 */
import { type Anchor, type AnyDiff, engineFor, type FileKind } from '../../engine';
import { DOCX_KINDS, kindCounts, type KindKey, XLSX_KINDS } from '../../shared/kinds';
import { HttpError } from '../errors';
import type { ChangeRequestStatus, DiffSummaryRow } from '../rows';
import type { WorkflowCore } from './core';

/**
 * Version of the stored diff summaries. Change it when the diff engine starts
 * counting differently, so summaries stored by the old engine are ignored.
 */
const DIFF_SUMMARY_VERSION = 'diff-3';

/** When picking an example change request for a kind of change: open ones first... */
const OPEN_EXAMPLE_BONUS = 100;
/** ...then the one with the fewest kinds of change in it, the most focused example. */
const FOCUSED_EXAMPLE_WEIGHT = 50;

export interface DiffSummary {
  kind: FileKind;
  counts: Record<string, number> | null;
  summary: string;
}

/** The change request that best shows one kind of change, for the "where to look" list. */
export interface KindExample {
  kind: KindKey;
  crId: number;
  number: number;
  title: string;
  status: string;
  workspaceId: number;
  /** how many changes of this kind it has */
  n: number;
}

/** The engine's diff of two versions of the same file. */
export async function compareVersions(
  core: WorkflowCore,
  fromId: number,
  toId: number,
): Promise<AnyDiff> {
  const { db, records, models } = core;
  const a = records.version(fromId);
  const b = records.version(toId);
  if (a.file_id !== b.file_id) throw new HttpError(400, 'Versions belong to different files.');
  const kind = records.file(a.file_id).kind;
  const [before, after] = await Promise.all([models.get(kind, a.blob), models.get(kind, b.blob)]);
  return models.memoize(`diff:${a.blob}:${b.blob}`, () => {
    const diff = engineFor(kind).diff(before, after);
    db.run(
      'INSERT OR IGNORE INTO diff_summaries (a_blob, b_blob, engine, counts, summary) VALUES (?,?,?,?,?)',
      a.blob,
      b.blob,
      DIFF_SUMMARY_VERSION,
      JSON.stringify(diff.counts),
      diff.summary,
    );
    return diff;
  });
}

/** Counts and summary of what changed between two versions; read from the database when known. */
export async function diffSummary(
  core: WorkflowCore,
  fromId: number,
  toId: number,
): Promise<DiffSummary> {
  const { db, records } = core;
  const a = records.version(fromId);
  const b = records.version(toId);
  const kind = records.file(a.file_id).kind;
  if (a.blob === b.blob) return { kind, counts: null, summary: 'No changes yet' };
  const stored = db.get<Pick<DiffSummaryRow, 'counts' | 'summary'>>(
    'SELECT counts, summary FROM diff_summaries WHERE a_blob = ? AND b_blob = ? AND engine = ?',
    a.blob,
    b.blob,
    DIFF_SUMMARY_VERSION,
  );
  if (stored) return { kind, counts: JSON.parse(stored.counts), summary: stored.summary };
  const diff = await compareVersions(core, fromId, toId);
  return { kind, counts: { ...diff.counts }, summary: diff.summary };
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
  const { records, models } = core;
  const a = records.version(fromVersionId);
  const b = records.version(toVersionId);
  const [from, to] = await Promise.all([models.get(kind, a.blob), models.get(kind, b.blob)]);
  return models.memoize(`anchor:${a.blob}:${b.blob}:${JSON.stringify(anchor)}`, () =>
    engineFor(kind).mapAnchor(from, to, anchor),
  );
}

/**
 * For each kind of change, the change request that shows it best (open ones
 * first, then the one most focused on that kind), so a first-time viewer can
 * go straight to "a formula change" or "a deleted column". Reads only the
 * stored summaries, so it never parses a file.
 */
export function kindExamples(core: WorkflowCore): KindExample[] {
  const candidates = core.db.all<{
    id: number;
    number: number;
    title: string;
    status: ChangeRequestStatus;
    workspace_id: number;
    kind: FileKind;
    counts: string;
  }>(
    `
      SELECT cr.id, cr.number, cr.title, cr.status, cr.workspace_id, f.kind, s.counts
      FROM change_requests cr JOIN drafts d ON d.id = cr.draft_id JOIN files f ON f.id = cr.file_id
      JOIN versions b ON b.id = d.base_version_id JOIN versions h ON h.id = d.head_version_id
      JOIN diff_summaries s ON s.a_blob = b.blob AND s.b_blob = h.blob AND s.engine = ?
      WHERE cr.status != 'closed'`,
    DIFF_SUMMARY_VERSION,
  );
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
        workspaceId: best.candidate.workspace_id,
        n: best.n,
      });
  }
  return examples;
}
