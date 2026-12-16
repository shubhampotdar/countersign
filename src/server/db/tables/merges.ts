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
         not_recalculated, merge_checks, approvals, not_carried)
       VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)`,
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

  /** Attempts the self-check refused, oldest first. */
  refused(crId: number): MergeRow[] {
    return this.rows.all('SELECT * FROM merges WHERE cr_id = ? AND ok = 0 ORDER BY id', crId);
  }
}
