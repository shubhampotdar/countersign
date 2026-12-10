/** The activity feed: what happened to a workspace, a file or a change request, and who did it. */
import type { Connection } from '../connection';
import { timestamp } from '../time';

export interface EventRow {
  id: number;
  workspaceId: number | null;
  fileId: number | null;
  crId: number | null;
  type: string;
  actorId: string | null;
  /** JSON object */
  data: string | null;
  createdAt: string;
}

/** What an event is about; stored so each page can list its own activity. */
export interface EventScope {
  workspace?: number;
  file?: number;
  cr?: number;
}

export class Events {
  constructor(private readonly sql: Connection) {}

  /** `actor` is null for what the system did (checks, a merge's self-check). */
  insert(
    type: string,
    actor: string | null,
    scope: EventScope,
    data: Record<string, unknown>,
  ): void {
    this.sql.run(
      'INSERT INTO events (workspace_id, file_id, cr_id, type, actor_id, data, created_at) VALUES (?,?,?,?,?,?,?)',
      scope.workspace ?? null,
      scope.file ?? null,
      scope.cr ?? null,
      type,
      actor,
      JSON.stringify(data),
      timestamp(),
    );
  }

  /** Oldest first. */
  /** A page of a change request's timeline, oldest first: `limit` events after `after`. */
  pageOfChangeRequest(crId: number, after: number, limit: number): EventRow[] {
    return this.sql.all<EventRow>(
      'SELECT * FROM events WHERE cr_id = ? AND id > ? ORDER BY id LIMIT ?',
      crId,
      after,
      limit,
    );
  }

  /** A page of a change request's timeline, newest first: `limit` events below `below`. */
  pageOfChangeRequestBefore(crId: number, below: number, limit: number): EventRow[] {
    return this.sql.all<EventRow>(
      'SELECT * FROM events WHERE cr_id = ? AND id < ? ORDER BY id DESC LIMIT ?',
      crId,
      below,
      limit,
    );
  }

  countOfChangeRequest(crId: number): number {
    return this.sql.scalar('SELECT COUNT(*) AS n FROM events WHERE cr_id = ?', crId);
  }

  ofChangeRequest(crId: number): EventRow[] {
    return this.sql.all<EventRow>('SELECT * FROM events WHERE cr_id = ? ORDER BY id', crId);
  }

  /** The latest `limit` events, newest first. */
  latestInWorkspace(workspaceId: number, limit: number): EventRow[] {
    return this.sql.all<EventRow>(
      'SELECT * FROM events WHERE workspace_id = ? ORDER BY id DESC LIMIT ?',
      workspaceId,
      limit,
    );
  }

  /** The latest `limit` events, newest first. */
  latestForFile(fileId: number, limit: number): EventRow[] {
    return this.sql.all<EventRow>(
      'SELECT * FROM events WHERE file_id = ? ORDER BY id DESC LIMIT ?',
      fileId,
      limit,
    );
  }
}
