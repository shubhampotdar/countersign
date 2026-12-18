/** Reviews: approvals and requests for changes, each bound to the exact bytes reviewed. */
import type { Connection } from '../connection';
import { FlagReader } from '../flags';
import { timestamp } from '../time';

export type ReviewState = 'approved' | 'changes_requested';

export interface ReviewRow {
  id: number;
  crId: number;
  userId: string;
  state: ReviewState;
  body: string;
  versionId: number;
  createdAt: string;
  /** SHA-256 of the exact bytes that were reviewed */
  versionSha: string | null;
  dismissed: boolean;
  dismissedReason: string | null;
  dismissedAt: string | null;
  /** the file's row keys when it was given (`rowKeysId`); null when given before they were kept */
  rowKeys: string | null;
}

export class Reviews {
  private readonly rows: FlagReader<ReviewRow, 'dismissed'>;

  constructor(private readonly sql: Connection) {
    this.rows = new FlagReader(sql, ['dismissed']);
  }

  /** Oldest first. */
  ofChangeRequest(crId: number): ReviewRow[] {
    return this.rows.all('SELECT * FROM reviews WHERE cr_id = ? ORDER BY id', crId);
  }

  insert(r: {
    crId: number;
    userId: string;
    state: ReviewState;
    body: string;
    versionId: number;
    versionSha: string;
    rowKeys: string;
  }): void {
    this.sql.run(
      'INSERT INTO reviews (cr_id, user_id, state, body, version_id, version_sha, row_keys, created_at) VALUES (?,?,?,?,?,?,?,?)',
      r.crId,
      r.userId,
      r.state,
      r.body,
      r.versionId,
      r.versionSha,
      r.rowKeys,
      timestamp(),
    );
  }

  /** Dismiss every approval still standing; returns the people whose approval it was. */
  dismissApprovals(crId: number, reason: string): string[] {
    const standing = this.sql.all<{ userId: string }>(
      "SELECT user_id FROM reviews WHERE cr_id = ? AND state = 'approved' AND dismissed = 0",
      crId,
    );
    if (standing.length)
      this.sql.run(
        "UPDATE reviews SET dismissed = 1, dismissed_reason = ?, dismissed_at = ? WHERE cr_id = ? AND state = 'approved' AND dismissed = 0",
        reason,
        timestamp(),
        crId,
      );
    return standing.map((r) => r.userId);
  }
}
