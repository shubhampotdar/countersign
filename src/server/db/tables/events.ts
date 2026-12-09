/** The activity feed: what happened to a workspace, a file or a change request, and who did it. */
import type { Connection } from '../connection';
import { timestamp } from '../time';

export interface EventRow {
  id: number;
  workspace_id: number | null;
  file_id: number | null;
  cr_id: number | null;
  type: string;
  actor_id: string | null;
  /** JSON object */
  data: string | null;
  created_at: string;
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
