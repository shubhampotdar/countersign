/** Merge attempts: what was decided, how the file was written, and what its self-check found. */
import type { Connection } from '../connection';
import { timestamp } from '../time';
import type { Flag } from './workspaces';

/** How the merged file was written: Main's file patched in place, the draft's copied, or rebuilt. */
export type MergeWriter = 'copy' | 'patch' | 'rebuild';

export interface MergeRow {
  id: number;
  cr_id: number;
  base_version_id: number;
  main_version_id: number;
  draft_version_id: number;
  /** null when the self-check refused the merge */
  merged_version_id: number | null;
  merged_by: string;
  created_at: string;
  ok: Flag;
  /** JSON MergeDecision[] */
  decisions: string | null;
  /** JSON SelfCheckResult */
  self_check: string | null;
  writer: MergeWriter | null;
  /** JSON string[] */
  notices: string | null;
  /** JSON ImpactReport */
  impact: string | null;
  /** JSON Interactions */
  interactions: string | null;
}

export type NewMerge = Omit<MergeRow, 'id' | 'created_at'>;

export class Merges {
  constructor(private readonly sql: Connection) {}

  insert(m: NewMerge): void {
    this.sql.run(
      `INSERT INTO merges (cr_id, base_version_id, main_version_id, draft_version_id, merged_version_id, merged_by,
         created_at, ok, decisions, self_check, writer, notices, impact, interactions)
       VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)`,
      m.cr_id,
      m.base_version_id,
      m.main_version_id,
      m.draft_version_id,
      m.merged_version_id,
      m.merged_by,
      timestamp(),
      m.ok,
      m.decisions,
      m.self_check,
      m.writer,
      m.notices,
      m.impact,
      m.interactions,
    );
  }

  /** The latest attempt, refused or not. */
  latest(crId: number): MergeRow | undefined {
    return this.sql.get<MergeRow>(
      'SELECT * FROM merges WHERE cr_id = ? ORDER BY id DESC LIMIT 1',
      crId,
    );
  }

  /** The merge that went through. */
  succeeded(crId: number): MergeRow | undefined {
    return this.sql.get<MergeRow>(
      'SELECT * FROM merges WHERE cr_id = ? AND ok = 1 ORDER BY id DESC LIMIT 1',
      crId,
    );
  }

  /** Attempts the self-check refused, oldest first. */
  refused(crId: number): MergeRow[] {
    return this.sql.all<MergeRow>(
      'SELECT * FROM merges WHERE cr_id = ? AND ok = 0 ORDER BY id',
      crId,
    );
  }
}
