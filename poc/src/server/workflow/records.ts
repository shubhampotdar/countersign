/**
 * Typed lookups of single records, and the event log. Every operation starts
 * from these: a missing id becomes a 404 (or a 400 for an unknown user) here,
 * so callers can assume the record exists.
 */
import type { Db } from '../db';
import { HttpError } from '../errors';
import type {
  ChangeRequestRow,
  DraftRow,
  FileRow,
  UserRow,
  VersionRow,
  WorkspaceRow,
} from '../rows';

/** What an event is about; stored so each page can list its own activity. */
export interface EventScope {
  workspace?: number;
  file?: number;
  cr?: number;
}

export class Records {
  constructor(private readonly db: Db) {}

  user(id: string): UserRow {
    const row = this.db.get<UserRow>('SELECT * FROM users WHERE id = ?', id);
    if (!row) throw new HttpError(400, `Unknown user ${id}`);
    return row;
  }

  workspace(id: number): WorkspaceRow {
    const row = this.db.get<WorkspaceRow>('SELECT * FROM workspaces WHERE id = ?', id);
    if (!row) throw new HttpError(404, 'Workspace not found');
    return row;
  }

  file(id: number): FileRow {
    const row = this.db.get<FileRow>('SELECT * FROM files WHERE id = ?', id);
    if (!row) throw new HttpError(404, 'File not found');
    return row;
  }

  draft(id: number): DraftRow {
    const row = this.db.get<DraftRow>('SELECT * FROM drafts WHERE id = ?', id);
    if (!row) throw new HttpError(404, 'Draft not found');
    return row;
  }

  version(id: number): VersionRow {
    const row = this.db.get<VersionRow>('SELECT * FROM versions WHERE id = ?', id);
    if (!row) throw new HttpError(404, 'Version not found');
    return row;
  }

  cr(id: number): ChangeRequestRow {
    const row = this.db.get<ChangeRequestRow>('SELECT * FROM change_requests WHERE id = ?', id);
    if (!row) throw new HttpError(404, 'Change request not found');
    return row;
  }

  /** The change request under review for a draft, if there is one (at most one is open). */
  openCrForDraft(draftId: number): ChangeRequestRow | undefined {
    return this.db.get<ChangeRequestRow>(
      "SELECT * FROM change_requests WHERE draft_id = ? AND status = 'open'",
      draftId,
    );
  }

  /** "Main version 3 (IC version)" or "draft “Q3 update” version 2". */
  versionLabel(v: VersionRow): string {
    if (v.draft_id) return `draft “${this.draft(v.draft_id).name}” version ${v.number}`;
    return `Main version ${v.number}${v.tag ? ` (${v.tag})` : ''}`;
  }

  /** Append to the activity log. `actor` is null for things the system did (checks, merge self-check). */
  event(
    type: string,
    actor: string | null,
    scope: EventScope,
    data: Record<string, unknown> = {},
  ): void {
    this.db.run(
      'INSERT INTO events (workspace_id, file_id, cr_id, type, actor_id, data, created_at) VALUES (?,?,?,?,?,?,?)',
      scope.workspace ?? null,
      scope.file ?? null,
      scope.cr ?? null,
      type,
      actor,
      JSON.stringify(data),
      this.db.now(),
    );
  }
}
