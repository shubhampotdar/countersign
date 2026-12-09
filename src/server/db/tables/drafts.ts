/** Drafts: a line of versions that starts from a version of Main, like a branch. */
import type { Connection } from '../connection';
import { timestamp } from '../time';

export type DraftStatus = 'active' | 'merged' | 'closed';

export interface DraftRow {
  id: number;
  file_id: number;
  name: string;
  created_by: string;
  created_at: string;
  base_version_id: number;
  head_version_id: number;
  status: DraftStatus;
}

export class Drafts {
  constructor(private readonly sql: Connection) {}

  get(id: number): DraftRow | undefined {
    return this.sql.get<DraftRow>('SELECT * FROM drafts WHERE id = ?', id);
  }

  /** Newest first. */
  ofFile(fileId: number): DraftRow[] {
    return this.sql.all<DraftRow>(
      'SELECT * FROM drafts WHERE file_id = ? ORDER BY id DESC',
      fileId,
    );
  }

  countActive(fileId: number): number {
    return this.sql.scalar(
      "SELECT COUNT(*) AS n FROM drafts WHERE file_id = ? AND status = 'active'",
      fileId,
    );
  }

  /** A new draft's head is its base until a version is added. */
  insert(d: { fileId: number; name: string; createdBy: string; baseVersionId: number }): number {
    return this.sql.run(
      'INSERT INTO drafts (file_id, name, created_by, created_at, base_version_id, head_version_id) VALUES (?,?,?,?,?,?)',
      d.fileId,
      d.name,
      d.createdBy,
      timestamp(),
      d.baseVersionId,
      d.baseVersionId,
    ).id;
  }

  setHead(id: number, versionId: number): void {
    this.sql.run('UPDATE drafts SET head_version_id = ? WHERE id = ?', versionId, id);
  }

  setStatus(id: number, status: DraftStatus): void {
    this.sql.run('UPDATE drafts SET status = ? WHERE id = ?', status, id);
  }
}
