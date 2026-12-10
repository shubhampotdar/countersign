/** Files: each a workbook or document with a line of Main versions. */
import type { FileKind } from '../../../engine';
import type { Connection } from '../connection';
import { timestamp } from '../time';

export interface FileRow {
  id: number;
  workspaceId: number;
  name: string;
  kind: FileKind;
  createdBy: string;
  createdAt: string;
  /** set in the same transaction that inserts the file, so never null when read */
  mainVersionId: number;
}

export class Files {
  constructor(private readonly sql: Connection) {}

  get(id: number): FileRow | undefined {
    return this.sql.get<FileRow>('SELECT * FROM files WHERE id = ?', id);
  }

  /** A page of the workspace's files, oldest first: `limit` of them after the file `after`. */
  pageInWorkspace(workspaceId: number, after: number, limit: number): FileRow[] {
    return this.sql.all<FileRow>(
      'SELECT * FROM files WHERE workspace_id = ? AND id > ? ORDER BY id LIMIT ?',
      workspaceId,
      after,
      limit,
    );
  }

  inWorkspace(workspaceId: number): FileRow[] {
    return this.sql.all<FileRow>(
      'SELECT * FROM files WHERE workspace_id = ? ORDER BY id',
      workspaceId,
    );
  }

  countInWorkspace(workspaceId: number): number {
    return this.sql.scalar('SELECT COUNT(*) AS n FROM files WHERE workspace_id = ?', workspaceId);
  }

  /** Names are unique in a workspace regardless of case, as they are on most file systems. */
  nameTaken(workspaceId: number, name: string): boolean {
    return !!this.sql.get(
      'SELECT id FROM files WHERE workspace_id = ? AND lower(name) = lower(?)',
      workspaceId,
      name,
    );
  }

  /** Insert without a Main version; set it with `setMainVersion` in the same transaction. */
  insert(f: { workspaceId: number; name: string; kind: FileKind; createdBy: string }): number {
    return this.sql.run(
      'INSERT INTO files (workspace_id, name, kind, created_by, created_at) VALUES (?,?,?,?,?)',
      f.workspaceId,
      f.name,
      f.kind,
      f.createdBy,
      timestamp(),
    ).id;
  }

  setMainVersion(fileId: number, versionId: number): void {
    this.sql.run('UPDATE files SET main_version_id = ? WHERE id = ?', versionId, fileId);
  }
}
