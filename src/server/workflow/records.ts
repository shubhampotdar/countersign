/**
 * Typed lookups of single records, and the event log. Every operation starts
 * from these: a missing id becomes a 404 (or a 400 for an unknown person)
 * here, so callers can assume the record exists.
 */
import type { Db } from '../db';
import type { ChangeRequestRow } from '../db/tables/change-requests';
import type { DraftRow } from '../db/tables/drafts';
import type { EventScope } from '../db/tables/events';
import type { FileRow } from '../db/tables/files';
import type { UserRow } from '../db/tables/users';
import type { VersionRow } from '../db/tables/versions';
import type { WorkspaceRow } from '../db/tables/workspaces';
import type { EventData } from '../../shared/api/records';
import { HttpError } from '../errors';

/** Something that happened, as the activity feed records it. */
export interface WorkflowEvent {
  type: string;
  actor: string | null;
  scope: EventScope;
  data: EventData;
}

export class Records {
  private readonly listeners = new Set<(event: WorkflowEvent) => void>();

  constructor(private readonly db: Db) {}

  /**
   * Hear every event as it is recorded, inside the same transaction, so what a
   * listener writes (a notification, a queued webhook delivery) is kept or
   * dropped with it. A listener must not throw.
   */
  listen(listener: (event: WorkflowEvent) => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  user(id: string): UserRow {
    const row = this.db.users.get(id);
    if (!row) throw new HttpError('invalid_request', `Unknown user ${id}`);
    return row;
  }

  workspace(id: number): WorkspaceRow {
    const row = this.db.workspaces.get(id);
    if (!row) throw new HttpError('not_found', 'Workspace not found');
    return row;
  }

  file(id: number): FileRow {
    const row = this.db.files.get(id);
    if (!row) throw new HttpError('not_found', 'File not found');
    return row;
  }

  draft(id: number): DraftRow {
    const row = this.db.drafts.get(id);
    if (!row) throw new HttpError('not_found', 'Draft not found');
    return row;
  }

  version(id: number): VersionRow {
    const row = this.db.versions.get(id);
    if (!row) throw new HttpError('not_found', 'Version not found');
    return row;
  }

  /**
   * A version of this file (on Main only, with `mainOnly`). Any other id, of a
   * file in another workspace included, is the same 404 as one that does not
   * exist, so a request cannot learn which ids exist elsewhere.
   */
  versionOf(fileId: number, id: number, mainOnly = false): VersionRow {
    const row = this.db.versions.get(id);
    if (!row || row.fileId !== fileId || (mainOnly && row.draftId !== null))
      throw new HttpError('not_found', 'Version not found');
    return row;
  }

  cr(id: number): ChangeRequestRow {
    const row = this.db.changeRequests.get(id);
    if (!row) throw new HttpError('not_found', 'Change request not found');
    return row;
  }

  /** The change request under review for a draft, if there is one (at most one is open). */
  openCrForDraft(draftId: number): ChangeRequestRow | undefined {
    return this.db.changeRequests.openOfDraft(draftId);
  }

  /** "Main version 3 (IC version)" or "draft “Q3 update” version 2". */
  versionLabel(v: VersionRow): string {
    if (v.draftId) return `draft “${this.draft(v.draftId).name}” version ${v.number}`;
    return `Main version ${v.number}${v.tag ? ` (${v.tag})` : ''}`;
  }

  /** Append to the activity log. `actor` is null for things the system did (checks, merge self-check). */
  event(type: string, actor: string | null, scope: EventScope, data: EventData = {}): void {
    this.db.events.insert(type, actor, scope, data);
    for (const listener of this.listeners) listener({ type, actor, scope, data });
  }
}
