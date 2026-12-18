/** Change requests, like pull requests, and the people asked to review each. */
import type { FileKind } from '../../../engine';
import type { Connection } from '../connection';
import { timestamp } from '../time';

export type ChangeRequestStatus = 'open' | 'merged' | 'closed';

export interface ChangeRequestRow {
  id: number;
  /** numbered per workspace, like pull requests per repository */
  number: number;
  workspaceId: number;
  fileId: number;
  draftId: number;
  title: string;
  description: string;
  authorId: string;
  status: ChangeRequestStatus;
  createdAt: string;
  updatedAt: string;
  mergedAt: string | null;
  mergedBy: string | null;
  mergeVersionId: number | null;
}

/** A change request with the stored diff counts of its draft, for picking examples. */
export interface ChangeRequestWithCounts {
  id: number;
  number: number;
  title: string;
  status: ChangeRequestStatus;
  workspaceId: number;
  kind: FileKind;
  fileId: number;
  /** JSON diff counts */
  counts: string;
  /** what the summary was stored by: the engine's counting, with the file's row keys if any */
  engine: string;
}

/** Which change requests a search wants; every field left out matches all. */
export interface ChangeRequestSearch {
  /** only workspaces this person is a member of */
  memberId?: string;
  workspaceId?: number;
  status?: ChangeRequestStatus;
  /** words that must all appear in the title, in any case */
  words?: readonly string[];
  authorId?: string;
  /** someone asked to review it */
  reviewerId?: string;
  fileId?: number;
}

/** A LIKE pattern matching `word` anywhere, with its own % and _ taken literally. */
function containing(word: string): string {
  return `%${word.replace(/[\\%_]/g, (c) => `\\${c}`)}%`;
}

export class ChangeRequests {
  constructor(private readonly sql: Connection) {}

  get(id: number): ChangeRequestRow | undefined {
    return this.sql.get<ChangeRequestRow>('SELECT * FROM change_requests WHERE id = ?', id);
  }

  /** Newest first. */
  /** A page of the workspace's change requests, newest first: `limit` of them before `before`. */
  pageInWorkspace(workspaceId: number, before: number, limit: number): ChangeRequestRow[] {
    return this.sql.all<ChangeRequestRow>(
      'SELECT * FROM change_requests WHERE workspace_id = ? AND id < ? ORDER BY id DESC LIMIT ?',
      workspaceId,
      before,
      limit,
    );
  }

  /** A page of the change requests `search` wants, newest first: `limit` of them before `before`. */
  search(search: ChangeRequestSearch, before: number, limit: number): ChangeRequestRow[] {
    const where = ['id < ?'];
    const args: Array<string | number> = [before];
    if (search.memberId !== undefined) {
      where.push('workspace_id IN (SELECT workspace_id FROM workspace_members WHERE user_id = ?)');
      args.push(search.memberId);
    }
    if (search.workspaceId !== undefined) {
      where.push('workspace_id = ?');
      args.push(search.workspaceId);
    }
    if (search.status !== undefined) {
      where.push('status = ?');
      args.push(search.status);
    }
    for (const word of search.words ?? []) {
      where.push("title LIKE ? ESCAPE '\\'");
      args.push(containing(word));
    }
    if (search.authorId !== undefined) {
      where.push('author_id = ?');
      args.push(search.authorId);
    }
    if (search.reviewerId !== undefined) {
      where.push('id IN (SELECT cr_id FROM cr_reviewers WHERE user_id = ?)');
      args.push(search.reviewerId);
    }
    if (search.fileId !== undefined) {
      where.push('file_id = ?');
      args.push(search.fileId);
    }
    return this.sql.all<ChangeRequestRow>(
      `SELECT * FROM change_requests WHERE ${where.join(' AND ')} ORDER BY id DESC LIMIT ?`,
      ...args,
      limit,
    );
  }

  inWorkspace(workspaceId: number): ChangeRequestRow[] {
    return this.sql.all<ChangeRequestRow>(
      'SELECT * FROM change_requests WHERE workspace_id = ? ORDER BY id DESC',
      workspaceId,
    );
  }

  /** The draft's latest change request, whatever its status. */
  latestOfDraft(draftId: number): ChangeRequestRow | undefined {
    return this.sql.get<ChangeRequestRow>(
      'SELECT * FROM change_requests WHERE draft_id = ? ORDER BY id DESC LIMIT 1',
      draftId,
    );
  }

  /** The draft's open change request; a draft has at most one. */
  openOfDraft(draftId: number): ChangeRequestRow | undefined {
    return this.sql.get<ChangeRequestRow>(
      "SELECT * FROM change_requests WHERE draft_id = ? AND status = 'open'",
      draftId,
    );
  }

  /** Ids of the open change requests on a file. */
  openIdsOfFile(fileId: number): number[] {
    return this.sql
      .all<{ id: number }>(
        "SELECT id FROM change_requests WHERE file_id = ? AND status = 'open' ORDER BY id",
        fileId,
      )
      .map((row) => row.id);
  }

  /** Ids of every open change request, newest first. */
  openIds(): number[] {
    return this.sql
      .all<{ id: number }>("SELECT id FROM change_requests WHERE status = 'open' ORDER BY id DESC")
      .map((row) => row.id);
  }

  /** How many change requests a workspace has in each status. */
  countByStatus(workspaceId: number): Record<'open' | 'merged' | 'closed', number> {
    const counts = { open: 0, merged: 0, closed: 0 };
    for (const row of this.sql.all<{ status: keyof typeof counts; n: number }>(
      'SELECT status, COUNT(*) AS n FROM change_requests WHERE workspace_id = ? GROUP BY status',
      workspaceId,
    ))
      counts[row.status] = row.n;
    return counts;
  }

  countOpenInWorkspace(workspaceId: number): number {
    return this.sql.scalar(
      "SELECT COUNT(*) AS n FROM change_requests WHERE workspace_id = ? AND status = 'open'",
      workspaceId,
    );
  }

  countOpenForFile(fileId: number): number {
    return this.sql.scalar(
      "SELECT COUNT(*) AS n FROM change_requests WHERE file_id = ? AND status = 'open'",
      fileId,
    );
  }

  nextNumber(workspaceId: number): number {
    return this.sql.scalar(
      'SELECT COALESCE(MAX(number),0)+1 AS n FROM change_requests WHERE workspace_id = ?',
      workspaceId,
    );
  }

  insert(cr: {
    number: number;
    workspaceId: number;
    fileId: number;
    draftId: number;
    title: string;
    description: string;
    authorId: string;
  }): number {
    const now = timestamp();
    return this.sql.run(
      `INSERT INTO change_requests (number, workspace_id, file_id, draft_id, title, description, author_id, created_at, updated_at)
       VALUES (?,?,?,?,?,?,?,?,?)`,
      cr.number,
      cr.workspaceId,
      cr.fileId,
      cr.draftId,
      cr.title,
      cr.description,
      cr.authorId,
      now,
      now,
    ).id;
  }

  /** Something happened on it: a version, a review, a comment. */
  touch(id: number): void {
    this.sql.run('UPDATE change_requests SET updated_at = ? WHERE id = ?', timestamp(), id);
  }

  setStatus(id: number, status: 'open' | 'closed'): void {
    this.sql.run(
      'UPDATE change_requests SET status = ?, updated_at = ? WHERE id = ?',
      status,
      timestamp(),
      id,
    );
  }

  markMerged(id: number, by: string, versionId: number): void {
    const now = timestamp();
    this.sql.run(
      "UPDATE change_requests SET status = 'merged', merged_at = ?, merged_by = ?, merge_version_id = ?, updated_at = ? WHERE id = ?",
      now,
      by,
      versionId,
      now,
      id,
    );
  }

  /** Change requests that are not closed and whose diff summary is stored under `engine`. */
  /** With summaries stored by `engine`, alone or with any row keys (`engine+…`). */
  withStoredCounts(engine: string): ChangeRequestWithCounts[] {
    return this.sql.all<ChangeRequestWithCounts>(
      `SELECT cr.id, cr.number, cr.title, cr.status, cr.workspace_id, f.kind, cr.file_id, s.counts, s.engine
       FROM change_requests cr JOIN drafts d ON d.id = cr.draft_id JOIN files f ON f.id = cr.file_id
       JOIN versions b ON b.id = d.base_version_id JOIN versions h ON h.id = d.head_version_id
       JOIN diff_summaries s ON s.a_blob = b.blob AND s.b_blob = h.blob
         AND (s.engine = ? OR s.engine LIKE ? || '+%')
       WHERE cr.status != 'closed'`,
      engine,
      engine,
    );
  }
}

/** Who is asked to review each change request. */
export class Reviewers {
  constructor(private readonly sql: Connection) {}

  of(crId: number): string[] {
    return this.sql
      .all<{ userId: string }>('SELECT user_id FROM cr_reviewers WHERE cr_id = ?', crId)
      .map((row) => row.userId);
  }

  /** Asking someone already asked changes nothing. */
  add(crId: number, userId: string): void {
    this.sql.run('INSERT OR IGNORE INTO cr_reviewers (cr_id, user_id) VALUES (?,?)', crId, userId);
  }

  clear(crId: number): void {
    this.sql.run('DELETE FROM cr_reviewers WHERE cr_id = ?', crId);
  }
}
