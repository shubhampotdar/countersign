/** Reviews: approvals and requests for changes, each bound to the exact bytes reviewed. */
import type { Connection } from '../connection';
import { timestamp } from '../time';
import type { Flag } from './workspaces';

export type ReviewState = 'approved' | 'changes_requested';

export interface ReviewRow {
  id: number;
  cr_id: number;
  user_id: string;
  state: ReviewState;
  body: string;
  version_id: number;
  created_at: string;
  /** SHA-256 of the exact bytes that were reviewed */
  version_sha: string | null;
  dismissed: Flag;
  dismissed_reason: string | null;
  dismissed_at: string | null;
}

export class Reviews {
  constructor(private readonly sql: Connection) {}

  /** Oldest first. */
  ofChangeRequest(crId: number): ReviewRow[] {
    return this.sql.all<ReviewRow>('SELECT * FROM reviews WHERE cr_id = ? ORDER BY id', crId);
  }

  insert(r: {
    crId: number;
    userId: string;
    state: ReviewState;
    body: string;
    versionId: number;
    versionSha: string;
  }): void {
    this.sql.run(
      'INSERT INTO reviews (cr_id, user_id, state, body, version_id, version_sha, created_at) VALUES (?,?,?,?,?,?,?)',
      r.crId,
      r.userId,
      r.state,
      r.body,
      r.versionId,
      r.versionSha,
      timestamp(),
    );
  }

  /** Dismiss every approval still standing; returns the people whose approval it was. */
  dismissApprovals(crId: number, reason: string): string[] {
    const standing = this.sql.all<{ user_id: string }>(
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
    return standing.map((r) => r.user_id);
  }
}
