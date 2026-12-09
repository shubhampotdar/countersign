/** Key outputs: the cells of a workbook a team watches, followed through every change. */
import type { Connection } from '../connection';
import { timestamp } from '../time';

export interface KeyOutputRow {
  id: number;
  file_id: number;
  label: string;
  sheet: string;
  r: number;
  c: number;
  /** the version whose coordinates sheet/r/c refer to; moved forward on every merge */
  version_id: number;
  position: number;
  created_by: string;
  created_at: string;
}

export class KeyOutputs {
  constructor(private readonly sql: Connection) {}

  get(id: number): KeyOutputRow | undefined {
    return this.sql.get<KeyOutputRow>('SELECT * FROM key_outputs WHERE id = ?', id);
  }

  /** In the order they were added. */
  ofFile(fileId: number): KeyOutputRow[] {
    return this.sql.all<KeyOutputRow>(
      'SELECT * FROM key_outputs WHERE file_id = ? ORDER BY position, id',
      fileId,
    );
  }

  /** Added after the file's other outputs. */
  insert(o: {
    fileId: number;
    label: string;
    sheet: string;
    r: number;
    c: number;
    versionId: number;
    createdBy: string;
  }): number {
    const position = this.sql.scalar(
      'SELECT COALESCE(MAX(position),0)+1 AS n FROM key_outputs WHERE file_id = ?',
      o.fileId,
    );
    return this.sql.run(
      'INSERT INTO key_outputs (file_id, label, sheet, r, c, version_id, position, created_by, created_at) VALUES (?,?,?,?,?,?,?,?,?)',
      o.fileId,
      o.label,
      o.sheet,
      o.r,
      o.c,
      o.versionId,
      position,
      o.createdBy,
      timestamp(),
    ).id;
  }

  remove(id: number): void {
    this.sql.run('DELETE FROM key_outputs WHERE id = ?', id);
  }

  /** Point it at the same cell in a newer version. */
  move(id: number, to: { sheet: string; r: number; c: number }, versionId: number): void {
    this.sql.run(
      'UPDATE key_outputs SET sheet = ?, r = ?, c = ?, version_id = ? WHERE id = ?',
      to.sheet,
      to.r,
      to.c,
      versionId,
      id,
    );
  }
}
