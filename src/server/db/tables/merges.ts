/** Merge attempts: what was decided, how the file was written, and what its self-check found. */
import type { Connection } from '../connection';
import { FlagReader } from '../flags';
import { timestamp } from '../time';

/** How the merged file was written: Main's file patched in place, the draft's copied, or rebuilt. */
export type MergeWriter = 'copy' | 'patch' | 'rebuild';

export interface MergeRow {
  id: number;
  crId: number;
  baseVersionId: number;
  mainVersionId: number;
  draftVersionId: number;
  /** null when the self-check refused the merge */
  mergedVersionId: number | null;
  mergedBy: string;
  createdAt: string;
  ok: boolean;
  /** JSON MergeDecision[] */
  decisions: string | null;
  /** JSON SelfCheckResult */
  selfCheck: string | null;
  writer: MergeWriter | null;
  /** JSON string[] */
  notices: string | null;
  /** JSON ImpactReport */
  impact: string | null;
  /** JSON Interactions */
  interactions: string | null;
  /** JSON string[]: parts the writer dropped, as "1 chart" */
  lost: string | null;
  /** JSON string[]: cells written with their old value, as 'S'!B4 */
  notRecalculated: string | null;
  /** JSON string[]: what a side changed that the merged file does not have, by place; null before migration 16 */
  notCarried: string | null;
  /** JSON MergeTimeCheck[]: checks run on Main and the merged file */
  mergeChecks: string | null;
  /** JSON: each review's verdict when the merge was recorded (ReviewVerdict[]); null before migration 10 */
  approvals: string | null;
  /**
   * a document's merge: 1 when two edits to different sentences of one paragraph were combined, 0
   * when each such paragraph was asked about (the workspace's choice, migration 20); null for a
   * workbook, and for a merge recorded before
   */
  combineWords: number | null;
  /**
   * a workbook's merge: the sheets its comparison matched rows by a key column (R3), as it reported
   * them when the merge was made (JSON {sheet, column, header}[], migration 22); null when rows
   * were matched by what they hold, and for a merge recorded before
   */
  rowsMatchedByKey: string | null;
  /**
   * a workbook's merge: how its comparison matched each sheet's rows, as it said when the merge was
   * made (JSON {sheet, by, uncertainRows}[], migration 23); null for a merge recorded before, for a
   * document's, and when that comparison could not be made
   */
  rowMatching: string | null;
  /**
   * a workbook's merge: the row keys it was made by (JSON {sheet, column}[], migration 25), so its
   * request is compared as it was merged; null for a document's and a merge recorded before
   */
  rowKeys: string | null;
}

export type NewMerge = Omit<MergeRow, 'id' | 'createdAt'>;

export class Merges {
  private readonly rows: FlagReader<MergeRow, 'ok'>;

  constructor(private readonly sql: Connection) {
    this.rows = new FlagReader(sql, ['ok']);
  }

  insert(m: NewMerge): void {
    const { id } = this.sql.run(
      `INSERT INTO merges (cr_id, base_version_id, main_version_id, draft_version_id, merged_version_id, merged_by,
         created_at, ok, decisions, self_check, writer, notices, impact, interactions, lost,
         not_recalculated, merge_checks, approvals, not_carried, combine_words, rows_matched_by_key, row_matching,
         row_keys)
       VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)`,
      m.crId,
      m.baseVersionId,
      m.mainVersionId,
      m.draftVersionId,
      m.mergedVersionId,
      m.mergedBy,
      timestamp(),
      m.ok ? 1 : 0,
      m.decisions,
      m.selfCheck,
      m.writer,
      m.notices,
      m.impact,
      m.interactions,
      m.lost,
      m.notRecalculated,
      m.mergeChecks,
      m.approvals ?? null,
      m.notCarried,
      m.combineWords,
      m.rowsMatchedByKey,
      m.rowMatching,
      m.rowKeys,
    );
    // each decision of a merge that went through, by conflict: one is read without the rest
    if (m.ok && m.decisions)
      this.sql.run(
        `INSERT OR IGNORE INTO merge_decisions (merge_id, conflict_id, decision)
           SELECT ?, json_extract(value, '$.id'), value FROM json_each(?)
           WHERE json_extract(value, '$.id') IS NOT NULL`,
        id,
        m.decisions,
      );
  }

  /** The latest attempt, refused or not. */
  latest(crId: number): MergeRow | undefined {
    return this.rows.get('SELECT * FROM merges WHERE cr_id = ? ORDER BY id DESC LIMIT 1', crId);
  }

  /**
   * Keep how a merge's comparison matched rows, for a merge recorded before it was kept
   * (evidence.ts): only where none is kept, so what a merge said is never replaced.
   */
  fillRowMatching(id: number, rowMatching: string): void {
    this.sql.run(
      'UPDATE merges SET row_matching = ? WHERE id = ? AND row_matching IS NULL',
      rowMatching,
      id,
    );
  }

  /** The merge that went through. */
  succeeded(crId: number): MergeRow | undefined {
    return this.rows.get(
      'SELECT * FROM merges WHERE cr_id = ? AND ok = 1 ORDER BY id DESC LIMIT 1',
      crId,
    );
  }

  /**
   * One decision of the merge that went through, as the merge kept it (JSON MergeDecision),
   * and when that merge was: read by conflict, without the rest of its decisions.
   */
  decision(crId: number, conflictId: string): { decision: string; createdAt: string } | undefined {
    return this.sql.get(
      `SELECT d.decision AS decision, m.created_at AS createdAt
         FROM merges m JOIN merge_decisions d ON d.merge_id = m.id
        WHERE m.id = (SELECT id FROM merges WHERE cr_id = ? AND ok = 1 ORDER BY id DESC LIMIT 1)
          AND d.conflict_id = ?`,
      crId,
      conflictId,
    );
  }

  /**
   * A page of the decisions the merge that went through kept (each JSON MergeDecision), in the
   * order it kept them, how many it kept, and when that merge was: read as a page in SQL, never
   * by parsing the whole list. None when no merge went through.
   */
  decisionsPage(
    crId: number,
    from: number,
    count: number,
  ): { total: number; decisions: string[]; createdAt: string; mergeId: number } {
    const merge = this.sql.get<{ id: number; total: number; createdAt: string }>(
      `SELECT id, created_at AS createdAt,
          CASE WHEN json_valid(decisions) AND json_type(decisions) = 'array'
            THEN json_array_length(decisions) ELSE 0 END AS total
         FROM merges WHERE cr_id = ? AND ok = 1 ORDER BY id DESC LIMIT 1`,
      crId,
    );
    if (!merge?.total)
      return {
        total: 0,
        decisions: [],
        createdAt: merge?.createdAt ?? '',
        mergeId: merge?.id ?? 0,
      };
    const rows = this.sql.all<{ decision: string }>(
      `SELECT d.value AS decision FROM merges m, json_each(m.decisions) d
        WHERE m.id = ? ORDER BY d.key LIMIT ? OFFSET ?`,
      merge.id,
      count,
      from,
    );
    return {
      total: merge.total,
      decisions: rows.map((r) => r.decision),
      createdAt: merge.createdAt,
      mergeId: merge.id,
    };
  }

  /** Attempts the self-check refused, oldest first. */
  refused(crId: number): MergeRow[] {
    return this.rows.all('SELECT * FROM merges WHERE cr_id = ? AND ok = 0 ORDER BY id', crId);
  }
}
